#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037500568440619 效果广告投放工作流 > 监控广告消耗进度（P2，meta_hit=false）
场景：棉朵BloomBaby「春季拉拉裤焕新」全域效果广告投放日度消耗监控。
      监控时点 2026-03-01 10:00:00 CST，业务日期 2026-02-28；档期 2026-02-20~2026-03-08。
      覆盖 12 个国内平台投放计划，执行消耗进度/ROI 双轨预警、激增/骤停/夜间异常识别、
      调价/关停判例匹配与预算执行偏差分析。
产出：attachments/ 5份xlsx + deliverables/ 1份7-Sheet含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date, timedelta

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037500568440619"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
CAMPAIGN = "春季拉拉裤焕新全域效果广告投放"
CAMPAIGN_CODE = "BB-ADT-2026SP"
MONITOR_TIME = "2026-03-01 10:00:00 CST"
BIZ_DATE = date(2026, 2, 28)
FLIGHT_START = date(2026, 2, 20)
FLIGHT_END = date(2026, 3, 8)
TIMEZONE = "CST"
UNIT = "CNY"

# ============================================================
# 一、投放计划、档期权重与输入参数（附件01/02/03可复算）
# ============================================================
PLANS = [
    dict(code="TM-BRAND", name="天猫品牌搜索防守计划", platform="天猫", objective="品牌词转化防守", audience="品牌搜索/店铺访问人群", budget=120000.0, target_roi=5.2, bid_type="搜索CPC", initial_bid=2.80, cpc=2.80, ctr=0.042, aov=139.0, pace_bias=1.02, roi_bias=1.05, owner="搜索投放组"),
    dict(code="TM-INTEREST", name="天猫母婴兴趣拉新计划", platform="天猫", objective="兴趣人群拉新", audience="母婴兴趣/孕期人群", budget=110000.0, target_roi=3.4, bid_type="引力魔方oCPM", initial_bid=36.00, cpc=3.50, ctr=0.031, aov=149.0, pace_bias=0.88, roi_bias=0.82, owner="效果投放组"),
    dict(code="JD-CATEGORY", name="京东纸尿裤类目搜索计划", platform="京东", objective="类目词成交", audience="纸尿裤/拉拉裤类目搜索人群", budget=125000.0, target_roi=4.4, bid_type="京东快车CPC", initial_bid=3.20, cpc=3.20, ctr=0.038, aov=145.0, pace_bias=1.01, roi_bias=1.00, owner="搜索投放组"),
    dict(code="JD-RETARGET", name="京东加购重定向计划", platform="京东", objective="加购未购召回", audience="近14天加购/收藏未购人群", budget=85000.0, target_roi=5.0, bid_type="京东展位oCPC", initial_bid=2.60, cpc=2.60, ctr=0.035, aov=142.0, pace_bias=0.98, roi_bias=1.12, owner="效果投放组"),
    dict(code="DY-LIVE", name="抖音直播间成交计划", platform="抖音", objective="直播间成交", audience="直播间互动/母婴达人相似人群", budget=180000.0, target_roi=3.8, bid_type="千川oCPM", initial_bid=28.00, cpc=1.80, ctr=0.026, aov=129.0, pace_bias=0.88, roi_bias=1.22, owner="直播投放组"),
    dict(code="DY-VIDEO", name="抖音短视频种草转化计划", platform="抖音", objective="短视频种草转化", audience="母婴内容互动/竞品兴趣人群", budget=135000.0, target_roi=2.8, bid_type="千川oCPM", initial_bid=24.00, cpc=1.50, ctr=0.024, aov=126.0, pace_bias=1.04, roi_bias=0.72, owner="内容投放组"),
    dict(code="PDD-PRICE", name="拼多多价格敏感搜索计划", platform="拼多多", objective="价格词成交", audience="价格敏感/促销搜索人群", budget=90000.0, target_roi=4.1, bid_type="搜索oCPX", initial_bid=1.30, cpc=1.30, ctr=0.033, aov=109.0, pace_bias=1.09, roi_bias=1.03, owner="效果投放组"),
    dict(code="PDD-NEW", name="拼多多新客场景计划", platform="拼多多", objective="新客拉新", audience="平台母婴新客/场景推荐人群", budget=80000.0, target_roi=3.2, bid_type="场景oCPX", initial_bid=1.20, cpc=1.20, ctr=0.028, aov=105.0, pace_bias=1.13, roi_bias=0.62, owner="效果投放组"),
    dict(code="XHS-SEED", name="小红书笔记种草计划", platform="小红书", objective="笔记种草到店", audience="母婴笔记阅读/互动人群", budget=75000.0, target_roi=2.4, bid_type="聚光oCPC", initial_bid=2.20, cpc=2.20, ctr=0.027, aov=152.0, pace_bias=0.97, roi_bias=0.88, owner="内容投放组"),
    dict(code="XHS-BRAND", name="小红书品牌搜索计划", platform="小红书", objective="品牌搜索承接", audience="品牌词/产品词搜索人群", budget=60000.0, target_roi=3.6, bid_type="搜索CPC", initial_bid=2.00, cpc=2.00, ctr=0.034, aov=151.0, pace_bias=0.82, roi_bias=0.94, owner="搜索投放组"),
    dict(code="WC-LOYAL", name="微信广告会员复购计划", platform="微信广告", objective="会员复购", audience="品牌会员/小程序老客人群", budget=70000.0, target_roi=5.5, bid_type="微信广告oCPM", initial_bid=32.00, cpc=2.50, ctr=0.030, aov=159.0, pace_bias=0.86, roi_bias=1.18, owner="私域投放组"),
    dict(code="KS-TRUST", name="快手信任电商计划", platform="快手", objective="信任电商成交", audience="老铁母婴/达人粉丝相似人群", budget=110000.0, target_roi=3.0, bid_type="磁力金牛oCPM", initial_bid=22.00, cpc=1.40, ctr=0.025, aov=118.0, pace_bias=1.03, roi_bias=0.76, owner="直播投放组"),
]
assert len(PLANS) == 12
TOTAL_BUDGET = sum(p["budget"] for p in PLANS)
assert round(TOTAL_BUDGET, 2) == 1240000.0
PLAN_BY_CODE = {p["code"]: p for p in PLANS}


def flight_weight(d):
    """日预算权重：首发日降权、周末加权、最后3天冲刺加权。"""
    w = 1.0
    if d == FLIGHT_START:
        w = 0.85
    if d.weekday() >= 5:
        w = 1.20
    if d >= date(2026, 3, 6):
        w = 1.25
    return w


FLIGHT = []
cur = FLIGHT_START
while cur <= FLIGHT_END:
    FLIGHT.append(dict(date=cur, iso=cur.isoformat(), weekday=cur.strftime("%a"), weight=flight_weight(d=cur)))
    cur += timedelta(days=1)
TOTAL_WEIGHT = sum(x["weight"] for x in FLIGHT)
ELAPSED_DAYS = 9
ELAPSED = FLIGHT[:ELAPSED_DAYS]
FUTURE = FLIGHT[ELAPSED_DAYS:]
ELAPSED_WEIGHT = sum(x["weight"] for x in ELAPSED)
FUTURE_WEIGHT = sum(x["weight"] for x in FUTURE)
PLANNED_PROGRESS = ELAPSED_WEIGHT / TOTAL_WEIGHT
assert len(FLIGHT) == 17 and ELAPSED_DAYS == 9 and len(FUTURE) == 8
assert BIZ_DATE == FLIGHT[ELAPSED_DAYS - 1]["date"]

# 日度投放扰动：前9天的基础消耗系数与ROI系数；业务日 idx=8 的异常由显式覆盖注入。
BASE_SPEND_FACTOR = [0.94, 1.04, 1.06, 0.98, 1.02, 0.97, 1.01, 1.03, 1.05]
BASE_ROI_FACTOR = [0.96, 1.05, 1.08, 0.98, 1.00, 1.02, 1.01, 1.03, 1.00]
SPEND_FACTOR_OVERRIDE = {
    ("JD-RETARGET", 8): 0.13,   # 骤然降速：预算保护开关误触发
    ("DY-VIDEO", 8): 2.00,      # 激增：泛娱乐相似人群扩量叠加出价上调
    ("XHS-SEED", 8): 1.31,      # 夜间测试预算未隔离导致放大
}
ROI_FACTOR_OVERRIDE = {
    ("JD-RETARGET", 8): 0.80 * PLAN_BY_CODE["JD-RETARGET"]["roi_bias"],
    ("DY-VIDEO", 8): 0.55 * PLAN_BY_CODE["DY-VIDEO"]["roi_bias"],
    ("XHS-SEED", 8): 0.65 * PLAN_BY_CODE["XHS-SEED"]["roi_bias"],
}

# 监测日24小时分时分布。夜间=00:00~05:59。
NORMAL_SPEND_W = [
    0.005, 0.004, 0.004, 0.005, 0.006, 0.008,
    0.015, 0.025, 0.035, 0.050, 0.060, 0.055,
    0.040, 0.040, 0.050, 0.055, 0.060, 0.060,
    0.075, 0.085, 0.080, 0.065, 0.065, 0.053,
]
assert abs(sum(NORMAL_SPEND_W) - 1.0) < 1e-9
XHS_NIGHT_PART = [0.04, 0.04, 0.05, 0.05, 0.05, 0.05]
XHS_SPEND_W = XHS_NIGHT_PART + [
    x * (1 - sum(XHS_NIGHT_PART)) / (1 - sum(NORMAL_SPEND_W[:6]))
    for x in NORMAL_SPEND_W[6:]
]
assert len(XHS_SPEND_W) == 24 and abs(sum(XHS_SPEND_W) - 1.0) < 1e-9
NIGHT_BASELINE_SHARE = {
    "TM-BRAND": 0.052, "TM-INTEREST": 0.061, "JD-CATEGORY": 0.057, "JD-RETARGET": 0.049,
    "DY-LIVE": 0.073, "DY-VIDEO": 0.068, "PDD-PRICE": 0.081, "PDD-NEW": 0.077,
    "XHS-SEED": 0.092, "XHS-BRAND": 0.055, "WC-LOYAL": 0.046, "KS-TRUST": 0.071,
}

# ============================================================
# 二、规则、判例与处置约束（附件04/05）
# ============================================================
DUAL_RULES = [
    ("MON-01", "消耗进度口径", "累计计划消耗=Σ(计划总预算×日预算权重/档期权重和)；累计实际消耗取附件02业务日及以前实际消耗", "进度比=累计实际消耗/累计计划消耗"),
    ("MON-02", "消耗超速红警", "进度比≥1.10", "预算消耗显著快于档期，需限量/降价或关停"),
    ("MON-03", "消耗超速橙警", "1.05≤进度比<1.10", "预算消耗偏快，需观察并设置日限额"),
    ("MON-04", "消耗欠速橙警", "0.80<进度比≤0.92", "预算消耗偏慢，优质ROI计划可提价补量"),
    ("MON-05", "消耗欠速红警", "进度比≤0.80", "存在预算执行落空风险"),
    ("MON-06", "ROI滚动口径", "滚动7日ROI=2026-02-22~2026-02-28归因GMV合计/消耗合计；ROI达成率=滚动7日ROI/目标ROI", "当日消耗达到当日计划50%以上时，当日ROI达成率纳入 supplemental 判定"),
    ("MON-07", "ROI红警", "滚动ROI达成率<0.80，或有效当日ROI达成率<0.60", "低效消耗红警"),
    ("MON-08", "ROI橙警/优效", "橙警：滚动ROI达成率<0.95或有效当日ROI达成率<0.80；优效：滚动ROI达成率≥1.10", "优效计划优先承接预算"),
]
ANOMALY_RULES = [
    ("ANO-01", "消耗激增", "业务日消耗/前7日日均消耗≥1.50且增量≥3,000元", "P0：倍率≥2.00或伴随ROI红警；否则P1"),
    ("ANO-02", "消耗骤停", "业务日消耗/前7日日均消耗≤0.30且前7日日均消耗≥1,000元", "P1：优先排查审核、余额、预算保护开关"),
    ("ANO-03", "夜间异常消耗", "00:00~05:59消耗占比≥25%且夜间消耗≥1,500元且夜间ROI≤非夜间ROI×50%", "P1：夜间降价或分时段暂停"),
    ("ANO-04", "预算前耗", "消耗进度-计划进度≥5.0pct且按滚动7日消耗速率预计至少提前1天耗尽", "P1：核对剩余预算与折扣返还"),
    ("ANO-05", "无效消耗", "业务日消耗≥3,000元且当日ROI≤1.00，或当日订单数为0", "P0：立即暂停素材/计划复核"),
]
ACTION_MATRIX = [
    ("ACT-01", "消耗超速红警 + ROI红警", "立即关停计划", "CASE-01", "防止低效预算继续前耗"),
    ("ACT-02", "消耗超速红警/橙警 + ROI正常或优效", "出价下调10%~15%并设置日限额95%", "CASE-02", "保留有效流量但降低前耗速度"),
    ("ACT-03", "ROI连续≥5天红警", "出价下调20%并收缩低质人群", "CASE-03", "给最后一次效率修复窗口"),
    ("ACT-04", "消耗骤停 + 滚动ROI优效", "2小时内排查恢复，预算保护不追罚", "CASE-04", "避免误伤优质计划"),
    ("ACT-05", "消耗欠速 + ROI优效或正常", "ROI优效出价上调12%并作为预算承接方；ROI正常小幅上调5%补进度", "CASE-05", "把预算优先迁移给高效率低消耗计划，正常效率仅小幅补进度"),
    ("ACT-06", "夜间异常消耗", "夜间00:00~05:59出价下调35%，无效则分时段暂停", "CASE-06", "切断低效夜间流量"),
    ("ACT-07", "消耗激增 + ROI红/橙警", "回滚出价20%并冻结扩量包", "CASE-07", "先恢复效率再评估扩量"),
    ("ACT-08", "消耗欠速 + ROI橙/红警", "不得追加预算，执行素材/落地页诊断", "CASE-08", "防止向低效计划补量"),
]
PRECEDENTS = [
    ("CASE-01", "2025-11-29 黑五返场短视频计划", "消耗进度比1.18、滚动ROI达成率0.66", "立即关停", "24小时节省低效消耗31,800元，7日GMV损失<1.5%"),
    ("CASE-02", "2025-12-06 京东类目词计划", "消耗进度比1.09、滚动ROI达成率1.04", "出价下调12%+日限额95%", "3日进度比回落至1.02，ROI维持目标上方"),
    ("CASE-03", "2026-01-09 快手达人相似人群计划", "连续6天ROI红警且素材CTR衰减", "出价下调20%+人群收缩", "低效消耗下降38%，ROI仍未达标后于48小时关停"),
    ("CASE-04", "2025-10-17 京东加购重定向计划", "预算保护开关误触发导致消耗降至13%", "2小时恢复+保持预算上限", "恢复后48小时ROI 5.4，未影响档期达成"),
    ("CASE-05", "2026-01-22 抖音直播成交计划", "消耗进度比0.89、滚动ROI达成率1.23", "出价上调12%+承接关停计划预算", "消耗补齐且滚动ROI维持4.6以上"),
    ("CASE-06", "2025-09-19 小红书笔记种草计划", "夜间消耗占比29%、夜间ROI仅为日间18%", "夜间出价下调35%", "夜间无效消耗下降72%，整体ROI提升0.31"),
    ("CASE-07", "2025-12-12 抖音短视频扩量计划", "消耗倍率2.10、当日ROI达成率0.41", "回滚出价20%+冻结扩量包", "次日消耗回落42%，ROI达成率回升至0.76"),
    ("CASE-08", "2025-08-25 天猫兴趣拉新计划", "消耗欠速但ROI橙警", "禁止追加预算，素材/落地页诊断", "避免约18,000元低效补量"),
]
REALLOC_RULES = [
    ("REALLOC-01", "预算释放", "关停计划未消耗预算=计划总预算-累计实际消耗，全部进入重配池", "不得把已消耗但低效部分记为节省"),
    ("REALLOC-02", "承接资格", "滚动ROI达成率≥1.10且消耗进度比≤0.95且无P0/P1异常", "承接方必须是优效欠速计划"),
    ("REALLOC-03", "承接上限", "单一计划增量预算上限=原计划总预算×20%", "防止预算过度集中"),
    ("REALLOC-04", "重配顺序", "按承接上限比例分配；未分配部分保留为机动金", "不为了消耗而消耗"),
]
PLATFORM_BID_RULES = [
    ("天猫", "搜索CPC/引力魔方", 0.80, 8.00, "单次±20%以内"),
    ("京东", "快车/展位", 0.80, 7.50, "单次±20%以内"),
    ("抖音", "千川oCPM", 8.00, 80.00, "单次±25%以内"),
    ("拼多多", "搜索/场景oCPX", 0.40, 5.00, "单次±20%以内"),
    ("小红书", "聚光oCPC/搜索CPC", 0.80, 6.00, "单次±20%以内"),
    ("微信广告", "朋友圈/小程序oCPM", 10.00, 90.00, "单次±25%以内"),
    ("快手", "磁力金牛oCPM", 6.00, 70.00, "单次±25%以内"),
]

# ============================================================
# 三、生成附件02日度明细与附件03分时明细
# ============================================================
def money(x):
    return round(float(x) + 0.0, 2)


def distribute_amount(total, weights):
    sw = sum(weights)
    vals = [money(total * w / sw) for w in weights]
    diff = money(total - sum(vals))
    if abs(diff) >= 0.005:
        idx = max(range(len(vals)), key=lambda i: weights[i])
        vals[idx] = money(vals[idx] + diff)
    return vals


def hour_efficiency(plan_code, hour):
    if plan_code == "XHS-SEED":
        return 0.18 if hour < 6 else 1.20
    if hour < 6:
        return 0.65
    if 18 <= hour <= 21:
        return 1.20
    if hour >= 22:
        return 0.90
    return 1.05


DAILY_ROWS = []
for p in PLANS:
    for idx, day in enumerate(ELAPSED):
        planned = money(p["budget"] * day["weight"] / TOTAL_WEIGHT)
        factor = SPEND_FACTOR_OVERRIDE.get((p["code"], idx), BASE_SPEND_FACTOR[idx] * p["pace_bias"])
        spend = money(planned * factor)
        roi_factor = ROI_FACTOR_OVERRIDE.get((p["code"], idx), BASE_ROI_FACTOR[idx] * p["roi_bias"])
        gmv = money(spend * p["target_roi"] * roi_factor)
        clicks = int(round(spend / p["cpc"])) if spend > 0 else 0
        impressions = int(round(clicks / p["ctr"])) if clicks else 0
        orders = int(round(gmv / p["aov"])) if gmv > 0 else 0
        DAILY_ROWS.append(dict(
            date=day["iso"], day_index=idx, weight=day["weight"], plan_code=p["code"], plan_name=p["name"],
            platform=p["platform"], objective=p["objective"], planned_spend=planned, actual_spend=spend,
            impressions=impressions, clicks=clicks, orders=orders, gmv=gmv,
            roi=(gmv / spend if spend else 0.0), roi_ratio=(gmv / spend / p["target_roi"] if spend else 0.0),
        ))

HOURLY_ROWS = []
for p in PLANS:
    cur_row = next(r for r in DAILY_ROWS if r["plan_code"] == p["code"] and r["day_index"] == ELAPSED_DAYS - 1)
    spend_w = XHS_SPEND_W if p["code"] == "XHS-SEED" else NORMAL_SPEND_W
    spend_vals = distribute_amount(cur_row["actual_spend"], spend_w)
    eff = [hour_efficiency(p["code"], h) for h in range(24)]
    gmv_w = [spend_w[h] * eff[h] for h in range(24)]
    gmv_vals = distribute_amount(cur_row["gmv"], gmv_w)
    for h in range(24):
        sp = spend_vals[h]
        gm = gmv_vals[h]
        clicks = int(round(sp / p["cpc"])) if sp > 0 else 0
        orders = int(round(gm / p["aov"])) if gm > 0 else 0
        HOURLY_ROWS.append(dict(
            date=BIZ_DATE.isoformat(), hour=h, hour_label=f"{h:02d}:00-{(h + 1) % 24:02d}:00",
            is_night=h < 6, plan_code=p["code"], plan_name=p["name"], platform=p["platform"],
            spend=sp, gmv=gm, roi=(gm / sp if sp else 0.0), clicks=clicks, orders=orders,
        ))

# ============================================================
# 四、监控指标、预警、异常与处置计算
# ============================================================
def mean(vals):
    return sum(vals) / len(vals) if vals else 0.0


def spend_status_of(pace):
    if pace >= 1.10:
        return "over_red", "消耗超速红警"
    if pace >= 1.05:
        return "over_orange", "消耗超速橙警"
    if pace <= 0.80:
        return "under_red", "消耗欠速红警"
    if pace <= 0.92:
        return "under_orange", "消耗欠速橙警"
    return "normal", "消耗正常"


def roi_status_of(rolling_ratio, current_ratio, significant_current):
    if rolling_ratio < 0.80 or (significant_current and current_ratio < 0.60):
        return "red", "ROI红警"
    if rolling_ratio < 0.95 or (significant_current and current_ratio < 0.80):
        return "orange", "ROI橙警"
    if rolling_ratio >= 1.10:
        return "good", "ROI优效"
    return "normal", "ROI正常"


def project_depletion(actual_cum, spend_per_weight, budget):
    cum = actual_cum
    if cum >= budget:
        return BIZ_DATE, 0
    for day in FUTURE:
        cum += spend_per_weight * day["weight"]
        if cum >= budget:
            return day["date"], (FLIGHT_END - day["date"]).days
    return None, -1


METRICS = {}
for p in PLANS:
    rows = sorted([r for r in DAILY_ROWS if r["plan_code"] == p["code"]], key=lambda x: x["day_index"])
    cur = rows[-1]
    planned_cum = sum(r["planned_spend"] for r in rows)
    actual_cum = sum(r["actual_spend"] for r in rows)
    gmv_cum = sum(r["gmv"] for r in rows)
    clicks_cum = sum(r["clicks"] for r in rows)
    orders_cum = sum(r["orders"] for r in rows)
    spend_progress = actual_cum / p["budget"]
    pace_ratio = actual_cum / planned_cum
    variance_amt = actual_cum - planned_cum
    variance_pp = spend_progress - PLANNED_PROGRESS
    s_code, s_label = spend_status_of(pace_ratio)

    rolling = rows[2:9]  # 2026-02-22~2026-02-28，含业务日
    rolling_spend = sum(r["actual_spend"] for r in rolling)
    rolling_gmv = sum(r["gmv"] for r in rolling)
    rolling_roi = rolling_gmv / rolling_spend if rolling_spend else 0.0
    rolling_ratio = rolling_roi / p["target_roi"] if p["target_roi"] else 0.0
    current_roi = cur["gmv"] / cur["actual_spend"] if cur["actual_spend"] else 0.0
    current_ratio = current_roi / p["target_roi"] if p["target_roi"] else 0.0
    significant_current = cur["actual_spend"] >= 0.5 * cur["planned_spend"]
    r_code, r_label = roi_status_of(rolling_ratio, current_ratio, significant_current)

    ratios = [r["gmv"] / r["actual_spend"] / p["target_roi"] if r["actual_spend"] else 0.0 for r in rows]
    consecutive_red = 0
    for x in reversed(ratios):
        if x < 0.80:
            consecutive_red += 1
        else:
            break

    prior7 = rows[1:8]  # 2026-02-21~2026-02-27，不含业务日
    # 日均消耗按分位口径先四舍五入，确保附件展示值、Excel公式分母与缓存值三者零误差一致。
    prior7_avg_spend = money(mean([r["actual_spend"] for r in prior7]))
    surge_ratio = cur["actual_spend"] / prior7_avg_spend if prior7_avg_spend else 0.0
    surge_delta = cur["actual_spend"] - prior7_avg_spend

    hrs = [h for h in HOURLY_ROWS if h["plan_code"] == p["code"]]
    night = [h for h in hrs if h["is_night"]]
    daypart = [h for h in hrs if not h["is_night"]]
    night_spend = sum(h["spend"] for h in night)
    night_gmv = sum(h["gmv"] for h in night)
    nonnight_spend = sum(h["spend"] for h in daypart)
    nonnight_gmv = sum(h["gmv"] for h in daypart)
    night_share = night_spend / cur["actual_spend"] if cur["actual_spend"] else 0.0
    night_roi = night_gmv / night_spend if night_spend else 0.0
    nonnight_roi = nonnight_gmv / nonnight_spend if nonnight_spend else 0.0
    night_roi_ratio = night_roi / nonnight_roi if nonnight_roi else 0.0

    run_rows = rows[2:9]
    spend_per_weight = mean([r["actual_spend"] / FLIGHT[r["day_index"]]["weight"] for r in run_rows])
    forecast_remaining = spend_per_weight * FUTURE_WEIGHT
    forecast_total = actual_cum + forecast_remaining
    forecast_deviation = forecast_total - p["budget"]
    forecast_deviation_rate = forecast_total / p["budget"] - 1
    depletion_date, early_days = project_depletion(actual_cum, spend_per_weight, p["budget"])

    m = dict(
        code=p["code"], name=p["name"], platform=p["platform"], objective=p["objective"], budget=p["budget"],
        target_roi=p["target_roi"], planned_cum=planned_cum, actual_cum=actual_cum, gmv_cum=gmv_cum,
        clicks_cum=clicks_cum, orders_cum=orders_cum, cum_roi=gmv_cum / actual_cum if actual_cum else 0.0,
        spend_progress=spend_progress, planned_progress=PLANNED_PROGRESS, pace_ratio=pace_ratio,
        variance_amt=variance_amt, variance_pp=variance_pp, spend_status=s_code, spend_label=s_label,
        rolling_spend=rolling_spend, rolling_gmv=rolling_gmv, rolling_roi=rolling_roi, rolling_ratio=rolling_ratio,
        current_planned=cur["planned_spend"], current_spend=cur["actual_spend"], current_gmv=cur["gmv"],
        current_roi=current_roi, current_ratio=current_ratio, significant_current=significant_current,
        roi_status=r_code, roi_label=r_label, consecutive_red=consecutive_red,
        prior7_avg_spend=prior7_avg_spend, surge_ratio=surge_ratio, surge_delta=surge_delta,
        night_spend=night_spend, night_gmv=night_gmv, nonnight_spend=nonnight_spend, nonnight_gmv=nonnight_gmv,
        night_share=night_share, night_roi=night_roi, nonnight_roi=nonnight_roi, night_roi_ratio=night_roi_ratio,
        night_baseline_share=NIGHT_BASELINE_SHARE[p["code"]],
        spend_per_weight=spend_per_weight, forecast_remaining=forecast_remaining,
        forecast_total=forecast_total, forecast_deviation=forecast_deviation,
        forecast_deviation_rate=forecast_deviation_rate,
        depletion_date=depletion_date.isoformat() if depletion_date else "档期内存量不足耗尽",
        early_days=early_days,
        warnings=[], anomalies=[],
    )
    if s_code != "normal":
        sev = "红警" if s_code.endswith("red") else "橙警"
        m["warnings"].append(dict(track="消耗进度", severity=sev, label=s_label, value=pace_ratio))
    if r_code in ("red", "orange"):
        m["warnings"].append(dict(track="ROI", severity="红警" if r_code == "red" else "橙警", label=r_label, value=rolling_ratio))

    if surge_ratio >= 1.50 and surge_delta >= 3000:
        sev = "P0" if surge_ratio >= 2.00 or r_code == "red" else "P1"
        m["anomalies"].append(dict(rule="ANO-01", type="消耗激增", severity=sev,
                                   value=surge_ratio, evidence=f"业务日消耗{cur['actual_spend']:.2f}元/前7日日均{prior7_avg_spend:.2f}元={surge_ratio:.2f}倍，增量{surge_delta:.2f}元"))
    if surge_ratio <= 0.30 and prior7_avg_spend >= 1000:
        m["anomalies"].append(dict(rule="ANO-02", type="消耗骤停", severity="P1",
                                   value=surge_ratio, evidence=f"业务日消耗{cur['actual_spend']:.2f}元仅为前7日日均{prior7_avg_spend:.2f}元的{surge_ratio:.2f}倍"))
    if night_share >= 0.25 and night_spend >= 1500 and night_roi <= nonnight_roi * 0.50:
        m["anomalies"].append(dict(rule="ANO-03", type="夜间异常消耗", severity="P1",
                                   value=night_share, evidence=f"夜间消耗{night_spend:.2f}元占{night_share:.1%}，夜间ROI{night_roi:.2f}仅为非夜间ROI{nonnight_roi:.2f}的{night_roi_ratio:.1%}"))
    if variance_pp >= 0.05 and early_days >= 1:
        m["anomalies"].append(dict(rule="ANO-04", type="预算前耗", severity="P1",
                                   value=variance_pp, evidence=f"消耗进度{spend_progress:.1%}领先计划{PLANNED_PROGRESS:.1%}共{variance_pp:.1%}，预计{depletion_date.isoformat() if depletion_date else '提前耗尽'}耗尽，提前{early_days}天"))
    if cur["actual_spend"] >= 3000 and (current_roi <= 1.00 or cur["orders"] == 0):
        m["anomalies"].append(dict(rule="ANO-05", type="无效消耗", severity="P0",
                                   value=current_roi, evidence=f"业务日消耗{cur['actual_spend']:.2f}元、ROI{current_roi:.2f}、订单{cur['orders']}笔"))
    METRICS[p["code"]] = m


def decide_action(m):
    types = {a["type"] for a in m["anomalies"]}
    if m["spend_status"] == "over_red" and m["roi_status"] == "red":
        return dict(action="立即关停计划，停止后续消耗并冻结剩余预算", cls="关停", bid_adj="关停", multiplier=0.0,
                    precedent="CASE-01", matrix="ACT-01", sla="2026-03-01 11:00前", owner=m.get("owner", "投放值班组"),
                    reason="消耗超速红警叠加ROI红警，符合即时关停判例")
    if m["consecutive_red"] >= 5 and m["roi_status"] == "red":
        return dict(action="出价下调20%并收缩低质人群；48小时复检不达标即关停", cls="调价", bid_adj="-20%", multiplier=0.78,
                    precedent="CASE-03", matrix="ACT-03", sla="2026-03-01 12:00前", owner=m.get("owner", "投放值班组"),
                    reason=f"ROI连续{m['consecutive_red']}天红警")
    if "消耗激增" in types and "夜间异常消耗" in types and m["roi_status"] in ("red", "orange"):
        return dict(action="回滚出价20%、冻结扩量包；夜间00:00~05:59出价再降35%", cls="调价", bid_adj="-20%；夜间-35%", multiplier=0.75,
                    precedent="CASE-07+CASE-06", matrix="ACT-07+ACT-06", sla="2026-03-01 12:00前", owner=m.get("owner", "投放值班组"),
                    reason="激增与夜间异常叠加且ROI红警")
    if "消耗激增" in types and m["roi_status"] in ("red", "orange"):
        return dict(action="回滚出价20%并冻结扩量包", cls="调价", bid_adj="-20%", multiplier=0.80,
                    precedent="CASE-07", matrix="ACT-07", sla="2026-03-01 12:00前", owner=m.get("owner", "投放值班组"),
                    reason="消耗激增伴随ROI红/橙警")
    if "夜间异常消耗" in types:
        return dict(action="夜间00:00~05:59出价下调35%，24小时无效则分时段暂停", cls="调价", bid_adj="夜间-35%", multiplier=0.94,
                    precedent="CASE-06", matrix="ACT-06", sla="2026-03-01 14:00前", owner=m.get("owner", "投放值班组"),
                    reason="夜间异常消耗")
    if "消耗骤停" in types:
        return dict(action="2小时内排查审核/余额/预算保护开关并恢复投放，保持预算上限不追罚", cls="恢复", bid_adj="不变", multiplier=1.0,
                    precedent="CASE-04", matrix="ACT-04", sla="2026-03-01 12:00前", owner=m.get("owner", "投放值班组"),
                    reason="消耗骤停但滚动ROI优效")
    if m["spend_status"] in ("under_orange", "under_red") and m["roi_status"] == "good":
        return dict(action="出价上调12%并列为关停预算承接方", cls="调价", bid_adj="+12%", multiplier=1.12,
                    precedent="CASE-05", matrix="ACT-05", sla="2026-03-01 18:00前", owner=m.get("owner", "投放值班组"),
                    reason="优效欠速，具备补量与预算承接价值")
    if m["spend_status"] in ("over_red", "over_orange") and m["roi_status"] in ("normal", "good"):
        return dict(action="出价下调10%并设置日限额95%", cls="调价", bid_adj="-10%", multiplier=0.90,
                    precedent="CASE-02", matrix="ACT-02", sla="2026-03-01 18:00前", owner=m.get("owner", "投放值班组"),
                    reason="有效流量保留但需压低前耗速度")
    if m["roi_status"] == "red":
        return dict(action="出价下调15%并替换低效素材", cls="调价", bid_adj="-15%", multiplier=0.85,
                    precedent="CASE-03", matrix="ACT-03", sla="2026-03-01 18:00前", owner=m.get("owner", "投放值班组"),
                    reason="ROI红警")
    if m["spend_status"] in ("under_orange", "under_red") and m["roi_status"] in ("orange", "red"):
        return dict(action="禁止追加预算，执行素材/落地页/人群诊断", cls="诊断", bid_adj="不变", multiplier=0.95,
                    precedent="CASE-08", matrix="ACT-08", sla="2026-03-02 12:00前", owner=m.get("owner", "投放值班组"),
                    reason="欠速并非可补量信号，效率未达标")
    if m["spend_status"] in ("under_orange", "under_red") and m["roi_status"] == "normal":
        return dict(action="出价小幅上调5%补进度，次日复核ROI", cls="调价", bid_adj="+5%", multiplier=1.05,
                    precedent="CASE-05", matrix="ACT-05", sla="2026-03-01 18:00前", owner=m.get("owner", "投放值班组"),
                    reason="ROI正常但消耗欠速")
    return dict(action="维持当前出价与预算，纳入次日例行监控", cls="维持", bid_adj="不变", multiplier=1.0,
                precedent="—", matrix="—", sla="次日10:00复检", owner=m.get("owner", "投放值班组"),
                reason="双轨无预警或预警不构成处置条件")


ACTIONS = {}
for p in PLANS:
    m = METRICS[p["code"]]
    a = decide_action({**m, "owner": p["owner"]})
    a["owner"] = p["owner"]
    ACTIONS[p["code"]] = a
    m["action"] = a
    m["adjusted_forecast_total"] = m["actual_cum"] + m["forecast_remaining"] * a["multiplier"]
    m["adjusted_forecast_deviation"] = m["adjusted_forecast_total"] - p["budget"]
    m["released_budget"] = max(0.0, p["budget"] - m["actual_cum"]) if a["cls"] == "关停" else 0.0

# 预算重配：关停释放 -> 优效欠速且无异常承接方，单计划承接上限20%。
shutdown_plans = [m for m in METRICS.values() if m["action"]["cls"] == "关停"]
released_total = sum(m["released_budget"] for m in shutdown_plans)
receiver_candidates = [
    m for m in METRICS.values()
    if m["action"]["matrix"] == "ACT-05" and m["roi_status"] == "good" and not m["anomalies"] and m["spend_status"] in ("under_orange", "under_red")
]
for m in receiver_candidates:
    m["realloc_cap"] = m["budget"] * 0.20
cap_total = sum(m.get("realloc_cap", 0.0) for m in receiver_candidates)
if cap_total > 0:
    scale = min(1.0, released_total / cap_total)
    for m in receiver_candidates:
        m["reallocated_in"] = money(m["realloc_cap"] * scale)
else:
    for m in METRICS.values():
        m["reallocated_in"] = 0.0
for m in METRICS.values():
    m.setdefault("reallocated_in", 0.0)
reallocated_total = sum(m["reallocated_in"] for m in METRICS.values())
reserve_after_realloc = released_total - reallocated_total

# 汇总指标
spend_warning_count = sum(1 for m in METRICS.values() if any(w["track"] == "消耗进度" for w in m["warnings"]))
roi_warning_count = sum(1 for m in METRICS.values() if any(w["track"] == "ROI" for w in m["warnings"]))
warning_trigger_count = sum(len(m["warnings"]) for m in METRICS.values())
anomaly_hit_count = sum(len(m["anomalies"]) for m in METRICS.values())
anomaly_plan_count = sum(1 for m in METRICS.values() if m["anomalies"])
price_adjust_count = sum(1 for m in METRICS.values() if m["action"]["cls"] == "调价")
shutdown_count = sum(1 for m in METRICS.values() if m["action"]["cls"] == "关停")
nonmaintain_action_count = sum(1 for m in METRICS.values() if m["action"]["cls"] != "维持")

TOTALS = dict(
    budget=sum(m["budget"] for m in METRICS.values()),
    planned_cum=sum(m["planned_cum"] for m in METRICS.values()),
    actual_cum=sum(m["actual_cum"] for m in METRICS.values()),
    gmv_cum=sum(m["gmv_cum"] for m in METRICS.values()),
    rolling_spend=sum(m["rolling_spend"] for m in METRICS.values()),
    rolling_gmv=sum(m["rolling_gmv"] for m in METRICS.values()),
    current_spend=sum(m["current_spend"] for m in METRICS.values()),
    current_gmv=sum(m["current_gmv"] for m in METRICS.values()),
    forecast_total=sum(m["forecast_total"] for m in METRICS.values()),
    adjusted_forecast_total=sum(m["adjusted_forecast_total"] for m in METRICS.values()),
)
TOTALS["cum_roi"] = TOTALS["gmv_cum"] / TOTALS["actual_cum"]
TOTALS["rolling_roi"] = TOTALS["rolling_gmv"] / TOTALS["rolling_spend"]
TOTALS["current_roi"] = TOTALS["current_gmv"] / TOTALS["current_spend"]
TOTALS["variance_amt"] = TOTALS["actual_cum"] - TOTALS["planned_cum"]
TOTALS["variance_rate"] = TOTALS["actual_cum"] / TOTALS["planned_cum"] - 1
TOTALS["spend_progress"] = TOTALS["actual_cum"] / TOTALS["budget"]
TOTALS["forecast_deviation"] = TOTALS["forecast_total"] - TOTALS["budget"]
TOTALS["adjusted_forecast_deviation"] = TOTALS["adjusted_forecast_total"] - TOTALS["budget"]

PLATFORM_SUMMARY = {}
for m in METRICS.values():
    x = PLATFORM_SUMMARY.setdefault(m["platform"], dict(platform=m["platform"], plans=0, budget=0.0, planned_cum=0.0, actual_cum=0.0, gmv_cum=0.0, forecast_total=0.0, adjusted_forecast_total=0.0))
    x["plans"] += 1
    for k in ("budget", "planned_cum", "actual_cum", "gmv_cum", "forecast_total", "adjusted_forecast_total"):
        x[k] += m[k]
for x in PLATFORM_SUMMARY.values():
    x["variance_amt"] = x["actual_cum"] - x["planned_cum"]
    x["variance_rate"] = x["actual_cum"] / x["planned_cum"] - 1
    x["cum_roi"] = x["gmv_cum"] / x["actual_cum"]
    x["forecast_deviation"] = x["forecast_total"] - x["budget"]
    x["adjusted_deviation"] = x["adjusted_forecast_total"] - x["budget"]

print("=== 核心监控结果 ===")
print(f"plans={len(PLANS)} warnings={warning_trigger_count} spend_warn={spend_warning_count} roi_warn={roi_warning_count}")
print(f"anomaly_hits={anomaly_hit_count} anomaly_plans={anomaly_plan_count} price_adjust={price_adjust_count} shutdown={shutdown_count}")
print(f"budget={TOTALS['budget']:.2f} planned={TOTALS['planned_cum']:.2f} actual={TOTALS['actual_cum']:.2f} variance={TOTALS['variance_amt']:.2f}")
print(f"released={released_total:.2f} reallocated={reallocated_total:.2f} reserve={reserve_after_realloc:.2f}")
for c in sorted(METRICS):
    m = METRICS[c]
    print(c, m["spend_status"], round(m["pace_ratio"], 3), m["roi_status"], round(m["rolling_ratio"], 3), [a["rule"] for a in m["anomalies"]], m["action"]["cls"], m["action"]["bid_adj"])

# ============================================================
# 五、样式与公式缓存工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}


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
    return r + len(rows)


def save_with_cache(wb, path):
    wb.save(path)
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


CNY = '#,##0.00'
CNY0 = '#,##0'
PCT1 = '0.0%'
PCT2 = '0.00%'
NUM2 = '0.00'
INT = '#,##0'

# ============================================================
# 六、附件01 投放计划与预算配置
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "监控范围"
table(ws, 1,
      ["项目", "内容"],
      [
          ["投放项目", f"{ENTITY}{CAMPAIGN}（{CAMPAIGN_CODE}）"],
          ["投放主体", COMPANY],
          ["监控时点", MONITOR_TIME],
          ["业务日期", BIZ_DATE.isoformat()],
          ["投放档期", f"{FLIGHT_START.isoformat()}~{FLIGHT_END.isoformat()}，共{len(FLIGHT)}天"],
          ["监控范围", f"{len(PLANS)}个国内平台效果广告计划，币种{UNIT}"],
          ["档期总预算", TOTAL_BUDGET],
          ["计划进度口径", f"截至业务日已消耗权重{ELAPSED_WEIGHT:.2f}/档期权重{TOTAL_WEIGHT:.2f}，计划进度{PLANNED_PROGRESS:.2%}"],
          ["监控目标", "消耗进度/ROI双轨预警，识别激增/骤停/夜间异常，输出调价/关停/预算重配决策"],
          ["数据粒度", "计划×日（附件02）+计划×小时（附件03）"],
      ],
      fmts={2: CNY}, widths=[18, 110],
      title=f"{ENTITY} · 附件01 {CAMPAIGN}监控范围与档期口径",
      notes=["口径：业务日2026-02-28为档期第9天；剩余8天含3天冲刺加权。所有金额均为CNY。"])
ws2 = wb.create_sheet("计划配置清单")
table(ws2, 1,
      ["计划代码", "计划名称", "平台", "投放目标", "定向人群", "总预算CNY", "目标ROI", "出价方式", "初始出价", "责任组"],
      [[p["code"], p["name"], p["platform"], p["objective"], p["audience"], p["budget"], p["target_roi"], p["bid_type"], p["initial_bid"], p["owner"]] for p in PLANS]
      + [["合计", "—", "—", "—", "—", TOTAL_BUDGET, "—", "—", "—", "—"]],
      fmts={6: CNY, 7: NUM2, 9: NUM2}, widths=[16, 30, 12, 18, 34, 14, 10, 18, 12, 14],
      title=f"{ENTITY} · 附件01 投放计划配置清单（{len(PLANS)}个计划）",
      notes=["目标ROI为平台归因GMV/消耗的经营口径；初始出价单位按各平台CPC/oCPM展示口径。",],
      bold_last=True)
ws3 = wb.create_sheet("日预算权重日历")
cal_rows = []
cum_w = 0.0
for x in FLIGHT:
    cum_w += x["weight"]
    phase = "首发降权" if x["date"] == FLIGHT_START else ("冲刺加权" if x["date"] >= date(2026, 3, 6) else ("周末加权" if x["date"].weekday() >= 5 else "常规 weekday"))
    cal_rows.append([x["iso"], x["weekday"], phase, x["weight"], money(TOTAL_BUDGET * x["weight"] / TOTAL_WEIGHT), cum_w / TOTAL_WEIGHT,
                     "已发生" if x["date"] <= BIZ_DATE else "未发生"])
table(ws3, 1,
      ["日期", "星期", "阶段", "预算权重", "理论日预算CNY", "累计计划进度", "状态"],
      cal_rows,
      fmts={4: NUM2, 5: CNY, 6: PCT2}, widths=[14, 10, 14, 12, 16, 14, 12],
      title=f"{ENTITY} · 附件01 投放档期日预算权重日历",
      notes=["权重规则：首发日0.85；周末1.20；2026-03-06~03-08冲刺1.25；其余weekday=1.00。累计计划进度=累计权重/18.40。"])
wb.save(os.path.join(ATT, "附件01_投放计划与预算配置.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 日度消耗与转化明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "计划日明细"
detail_rows = []
for r in sorted(DAILY_ROWS, key=lambda x: (x["plan_code"], x["day_index"])):
    detail_rows.append([r["date"], r["plan_code"], r["plan_name"], r["platform"], r["weight"], r["planned_spend"], r["actual_spend"], r["impressions"], r["clicks"], r["orders"], r["gmv"], r["roi"], r["roi_ratio"]])
table(ws, 1,
      ["日期", "计划代码", "计划名称", "平台", "预算权重", "计划消耗CNY", "实际消耗CNY", "曝光", "点击", "订单", "归因GMV CNY", "当日ROI", "当日ROI达成率"],
      detail_rows,
      fmts={5: NUM2, 6: CNY, 7: CNY, 8: INT, 9: INT, 10: INT, 11: CNY, 12: NUM2, 13: PCT1},
      widths=[13, 16, 28, 12, 10, 14, 14, 12, 10, 10, 15, 10, 14],
      title=f"{ENTITY} · 附件02 计划×日消耗与转化明细（2026-02-20~2026-02-28）",
      notes=["当日ROI=归因GMV/实际消耗；当日ROI达成率=当日ROI/计划目标ROI。计划消耗=计划总预算×日权重/18.40。"])
ws2 = wb.create_sheet("计划累计快照")
snap_rows = []
for c in [p["code"] for p in PLANS]:
    m = METRICS[c]
    snap_rows.append([c, m["name"], m["platform"], m["budget"], m["planned_cum"], m["actual_cum"], m["gmv_cum"], m["cum_roi"], m["pace_ratio"], m["variance_amt"], m["spend_progress"]])
table(ws2, 1,
      ["计划代码", "计划名称", "平台", "总预算CNY", "累计计划消耗CNY", "累计实际消耗CNY", "累计归因GMV CNY", "累计ROI", "进度比", "偏差金额CNY", "消耗进度"],
      snap_rows,
      fmts={4: CNY, 5: CNY, 6: CNY, 7: CNY, 8: NUM2, 9: NUM2, 10: CNY, 11: PCT1},
      widths=[16, 30, 12, 14, 16, 16, 17, 10, 10, 14, 12],
      title=f"{ENTITY} · 附件02 计划累计快照（截至{BIZ_DATE.isoformat()}）",
      notes=["累计快照由「计划日明细」逐行加总生成；交付物中的公式复算应以本附件日明细为唯一原始依据。"])
wb.save(os.path.join(ATT, "附件02_日度消耗与转化明细.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 监测日24小时分时日志
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "分时明细"
hour_rows = []
for h in sorted(HOURLY_ROWS, key=lambda x: (x["plan_code"], x["hour"])):
    hour_rows.append([h["date"], h["hour_label"], "夜间" if h["is_night"] else "非夜间", h["plan_code"], h["plan_name"], h["platform"], h["spend"], h["gmv"], h["roi"], h["clicks"], h["orders"]])
table(ws, 1,
      ["日期", "小时", "时段", "计划代码", "计划名称", "平台", "消耗CNY", "归因GMV CNY", "ROI", "点击", "订单"],
      hour_rows,
      fmts={7: CNY, 8: CNY, 9: NUM2, 10: INT, 11: INT},
      widths=[13, 15, 10, 16, 28, 12, 12, 14, 9, 9, 9],
      title=f"{ENTITY} · 附件03 监测日24小时分时消耗日志（{BIZ_DATE.isoformat()}）",
      notes=["夜间定义为00:00~05:59共6小时。每个计划24小时消耗/GMV合计与附件02业务日该行完全一致。"])
ws2 = wb.create_sheet("夜间分段汇总")
seg_rows = []
for p in PLANS:
    m = METRICS[p["code"]]
    seg_rows.append([p["code"], p["name"], p["platform"], m["current_spend"], m["night_spend"], m["night_share"], m["night_baseline_share"],
                     m["night_gmv"], m["night_roi"], m["nonnight_spend"], m["nonnight_gmv"], m["nonnight_roi"], m["night_roi_ratio"]])
table(ws2, 1,
      ["计划代码", "计划名称", "平台", "业务日消耗CNY", "夜间消耗CNY", "夜间消耗占比", "前7日夜间基线", "夜间GMV CNY", "夜间ROI", "非夜间消耗CNY", "非夜间GMV CNY", "非夜间ROI", "夜间/非夜间ROI比"],
      seg_rows,
      fmts={4: CNY, 5: CNY, 6: PCT1, 7: PCT1, 8: CNY, 9: NUM2, 10: CNY, 11: CNY, 12: NUM2, 13: PCT1},
      widths=[16, 28, 12, 14, 14, 13, 13, 14, 10, 15, 15, 10, 15],
      title=f"{ENTITY} · 附件03 夜间异常分段汇总（00:00~05:59）",
      notes=["ANO-03判定需同时满足：夜间占比≥25%、夜间消耗≥1,500元、夜间ROI≤非夜间ROI×50%。前7日夜间基线用于横向解释，不替代判定阈值。"])
wb.save(os.path.join(ATT, "附件03_监测日24小时分时日志.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 双轨预警规则与异常识别SOP
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "双轨预警规则"
table(ws, 1,
      ["规则编号", "规则名称", "判定口径", "业务含义"],
      [list(x) for x in DUAL_RULES],
      widths=[12, 20, 88, 48],
      title=f"{ENTITY} · 附件04 消耗进度/ROI双轨预警规则",
      notes=["双轨预警按「计划×轨道」计数：同一计划同时触发消耗预警与ROI预警计2条触发。"])
ws2 = wb.create_sheet("异常识别规则")
table(ws2, 1,
      ["规则编号", "异常类型", "判定条件", "严重级与处置提示"],
      [list(x) for x in ANOMALY_RULES],
      widths=[12, 18, 92, 54],
      title=f"{ENTITY} · 附件04 异常消耗识别规则 ANO-01~05",
      notes=["前7日日均消耗指2026-02-21~2026-02-27，不含业务日；滚动7日ROI指2026-02-22~2026-02-28，含业务日。"])
ws3 = wb.create_sheet("处置矩阵")
table(ws3, 1,
      ["矩阵编号", "触发组合", "标准动作", "判例锚点", "决策原则"],
      [list(x) for x in ACTION_MATRIX],
      widths=[12, 40, 58, 18, 50],
      title=f"{ENTITY} · 附件04 调价/关停/恢复/诊断处置矩阵",
      notes=["同一计划命中多条规则时按ACT-01→ACT-08优先级执行，交付物需列明优先级覆盖关系，不得重复下达相互冲突动作。"])
ws4 = wb.create_sheet("响应SLA")
table(ws4, 1,
      ["严重级", "响应SLA", "执行要求", "复核时点"],
      [
          ["P0", "1小时内", "立即关停/冻结/回滚，值班组长确认", "2026-03-01 11:00"],
          ["P1", "2小时内", "完成原因排查与出价/限额调整", "2026-03-01 12:00"],
          ["P2", "24小时内", "纳入次日复检清单", "2026-03-02 10:00"],
      ],
      widths=[10, 14, 72, 24],
      title=f"{ENTITY} · 附件04 异常响应SLA",
      notes=["P0/P1均要求在监控日上午完成；所有动作须在平台后台留痕并回写投放变更日志。"])
wb.save(os.path.join(ATT, "附件04_双轨预警规则与异常识别SOP.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 调价关停判例与预算重配基准
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "历史判例库"
table(ws, 1,
      ["判例编号", "历史场景", "触发证据", "历史动作", "结果复盘"],
      [list(x) for x in PRECEDENTS],
      widths=[12, 34, 52, 38, 56],
      title=f"{ENTITY} · 附件05 调价/关停判例库（CASE-01~08）",
      notes=["判例仅用于动作类型与幅度锚定；是否执行仍须以2026-02-28实际双轨指标为准。"])
ws2 = wb.create_sheet("预算重配规则")
table(ws2, 1,
      ["规则编号", "规则名称", "口径", "约束"],
      [list(x) for x in REALLOC_RULES],
      widths=[13, 18, 88, 54],
      title=f"{ENTITY} · 附件05 关停预算释放与重配规则",
      notes=["重配池只使用关停计划未消耗预算；承接方须同时满足ROI优效、消耗欠速、无P0/P1异常。"])
ws3 = wb.create_sheet("平台调价边界")
table(ws3, 1,
      ["平台", "出价产品", "最低出价", "最高出价", "单次调整约束"],
      [list(x) for x in PLATFORM_BID_RULES],
      fmts={3: NUM2, 4: NUM2},
      widths=[14, 24, 12, 12, 28],
      title=f"{ENTITY} · 附件05 平台出价调整边界",
      notes=["出价单位按平台产品定义；CPC为元/点击，oCPM为元/千次曝光。单次调价不得突破平台约束。"])
wb.save(os.path.join(ATT, "附件05_调价关停判例与预算重配基准.xlsx"))
print("att05 done")

# ============================================================
# 十一、deliverable《春季拉拉裤焕新广告投放日度消耗监控与预算执行偏差分析报告.xlsx》7 sheets
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()

# ---- Sheet1 监控总览与决策 ----
ws = wb.active
ws.title = "监控总览与决策"
summary_rows = [
    ["监控时点", MONITOR_TIME, "业务日期", BIZ_DATE.isoformat()],
    ["投放档期", f"{FLIGHT_START.isoformat()}~{FLIGHT_END.isoformat()}", "档期长度", f"{len(FLIGHT)}天"],
    ["监控计划数", len(PLANS), "覆盖平台数", len(PLATFORM_SUMMARY)],
    ["档期总预算CNY", money(TOTALS["budget"]), "计划进度", PLANNED_PROGRESS],
    ["累计计划消耗CNY", money(TOTALS["planned_cum"]), "累计实际消耗CNY", money(TOTALS["actual_cum"])],
    ["进度偏差金额CNY", money(TOTALS["variance_amt"]), "进度偏差率", TOTALS["variance_rate"]],
    ["累计归因GMV CNY", money(TOTALS["gmv_cum"]), "累计ROI", TOTALS["cum_roi"]],
    ["滚动7日ROI", TOTALS["rolling_roi"], "业务日ROI", TOTALS["current_roi"]],
    ["双轨预警触发数", warning_trigger_count, "消耗/ROI触发", f"{spend_warning_count}/{roi_warning_count}"],
    ["异常判例命中数", anomaly_hit_count, "涉及计划数", anomaly_plan_count],
    ["调价计划数", price_adjust_count, "关停计划数", shutdown_count],
    ["关停释放预算CNY", money(released_total), "重配/机动金CNY", f"{money(reallocated_total):,.2f}/{money(reserve_after_realloc):,.2f}"],
]
table(ws, 1,
      ["指标", "值", "指标", "值"],
      summary_rows,
      widths=[24, 38, 24, 38],
      title=f"{ENTITY} · {CAMPAIGN}日度消耗监控总览（{MONITOR_TIME}）",
      notes=[f"裁决摘要：{shutdown_count}个计划立即关停、{price_adjust_count}个计划调价、{nonmaintain_action_count}个计划需执行非维持动作；预算重配遵循REALLOC-01~04。"])
# 总览表为混合型键值表，逐格设置金额/百分比/整数格式，避免把计数误显示为两位小数。
for coord, fmt in {
    "B6": INT, "D6": INT,
    "B7": CNY, "D7": PCT2,
    "B8": CNY, "D8": CNY,
    "B9": CNY, "D9": PCT2,
    "B10": CNY, "D10": NUM2,
    "B11": NUM2, "D11": NUM2,
    "B12": INT, "B13": INT, "D13": INT, "B14": INT, "D14": INT,
    "B15": CNY,
}.items():
    ws[coord].number_format = fmt
ws.row_dimensions[1].height = 28

# ---- Sheet2 消耗进度监控 ----
ws = wb.create_sheet("消耗进度监控")
headers2 = ["计划代码", "平台", "总预算CNY", "累计计划CNY", "累计实际CNY", "消耗进度", "计划进度", "进度比", "偏差金额CNY", "偏差pct", "消耗状态", "预计耗尽日"]
rows2 = []
for i, p in enumerate(PLANS, 4):
    m = METRICS[p["code"]]
    rows2.append([
        p["code"], p["platform"], money(m["budget"]), money(m["planned_cum"]), money(m["actual_cum"]),
        (f"=E{i}/C{i}", round(m["spend_progress"], 6)),
        (f"=D{i}/C{i}", round(m["planned_progress"], 6)),
        (f"=E{i}/D{i}", round(m["pace_ratio"], 6)),
        (f"=E{i}-D{i}", money(m["variance_amt"])),
        (f"=F{i}-G{i}", round(m["variance_pp"], 6)),
        m["spend_label"], m["depletion_date"],
    ])
tr2 = 4 + len(rows2)
rows2.append(["合计", "—", money(TOTALS["budget"]), money(TOTALS["planned_cum"]), money(TOTALS["actual_cum"]),
              (f"=E{tr2}/C{tr2}", round(TOTALS["spend_progress"], 6)),
              (f"=D{tr2}/C{tr2}", round(TOTALS["planned_cum"] / TOTALS["budget"], 6)),
              (f"=E{tr2}/D{tr2}", round(TOTALS["actual_cum"] / TOTALS["planned_cum"], 6)),
              (f"=E{tr2}-D{tr2}", money(TOTALS["variance_amt"])),
              (f"=F{tr2}-G{tr2}", round(TOTALS["spend_progress"] - TOTALS["planned_cum"] / TOTALS["budget"], 6)),
              "总体偏快" if TOTALS["variance_amt"] > 0 else "总体偏慢", "—"])
table(ws, 1, headers2, rows2,
      fmts={3: CNY, 4: CNY, 5: CNY, 6: PCT1, 7: PCT1, 8: NUM2, 9: CNY, 10: PCT1},
      widths=[16, 12, 14, 15, 15, 11, 11, 10, 14, 10, 18, 15],
      title=f"{ENTITY} · 消耗进度监控明细（截至{BIZ_DATE.isoformat()}）",
      notes=["F/G/H/I/J列为真实Excel公式并写入OOXML缓存值；进度比判定阈值见MON-02~05。"],
      bold_last=True)

# ---- Sheet3 ROI双轨预警 ----
ws = wb.create_sheet("ROI双轨预警")
headers3 = ["计划代码", "平台", "目标ROI", "滚动7日消耗CNY", "滚动7日GMV CNY", "滚动7日ROI", "ROI达成率", "当日消耗CNY", "当日GMV CNY", "当日ROI", "当日达成率", "连续红警天数", "ROI状态", "消耗状态", "双轨预警"]
rows3 = []
for i, p in enumerate(PLANS, 4):
    m = METRICS[p["code"]]
    warn_text = "；".join(f"{w['track']}{w['severity']}" for w in m["warnings"]) or "无"
    rows3.append([
        p["code"], p["platform"], m["target_roi"], money(m["rolling_spend"]), money(m["rolling_gmv"]),
        (f"=E{i}/D{i}", round(m["rolling_roi"], 6)),
        (f"=F{i}/C{i}", round(m["rolling_ratio"], 6)),
        money(m["current_spend"]), money(m["current_gmv"]),
        (f"=I{i}/H{i}", round(m["current_roi"], 6)),
        (f"=J{i}/C{i}", round(m["current_ratio"], 6)),
        m["consecutive_red"], m["roi_label"], m["spend_label"], warn_text,
    ])
table(ws, 1, headers3, rows3,
      fmts={3: NUM2, 4: CNY, 5: CNY, 6: NUM2, 7: PCT1, 8: CNY, 9: CNY, 10: NUM2, 11: PCT1, 12: INT},
      widths=[16, 12, 10, 16, 16, 12, 12, 14, 14, 10, 12, 13, 12, 16, 30],
      title=f"{ENTITY} · ROI双轨预警明细（滚动7日{BIZ_DATE - timedelta(days=6)}~{BIZ_DATE}）".replace('-', '-'),
      notes=["滚动7日ROI=F列公式；有效当日ROI判定要求当日消耗≥当日计划50%。预警触发数按计划×轨道计数。"])

# ---- Sheet4 异常消耗识别 ----
ws = wb.create_sheet("异常消耗识别")
headers4 = ["计划代码", "平台", "业务日消耗CNY", "前7日日均CNY", "消耗倍率", "增量CNY", "夜间消耗CNY", "业务日消耗CNY(占比分母)", "夜间占比", "夜间GMV CNY", "夜间ROI", "非夜间ROI", "夜间/非夜间", "命中规则", "严重级", "证据摘要"]
rows4 = []
for i, p in enumerate(PLANS, 4):
    m = METRICS[p["code"]]
    rules = "；".join(f"{a['rule']} {a['type']}" for a in m["anomalies"]) or "未命中"
    sev = "/".join(sorted({a["severity"] for a in m["anomalies"]})) or "—"
    ev = "；".join(a["evidence"] for a in m["anomalies"]) or "无异常证据"
    rows4.append([
        p["code"], p["platform"], money(m["current_spend"]), money(m["prior7_avg_spend"]),
        (f"=C{i}/D{i}", round(m["surge_ratio"], 6)),
        (f"=C{i}-D{i}", money(m["surge_delta"])),
        money(m["night_spend"]), money(m["current_spend"]),
        (f"=G{i}/H{i}", round(m["night_share"], 6)),
        money(m["night_gmv"]),
        (f"=J{i}/G{i}", round(m["night_roi"], 6)),
        round(m["nonnight_roi"], 6),
        (f"=K{i}/L{i}", round(m["night_roi_ratio"], 6)),
        rules, sev, ev,
    ])
table(ws, 1, headers4, rows4,
      fmts={3: CNY, 4: CNY, 5: NUM2, 6: CNY, 7: CNY, 8: CNY, 9: PCT1, 10: CNY, 11: NUM2, 12: NUM2, 13: PCT1},
      widths=[16, 12, 14, 14, 10, 12, 14, 15, 10, 14, 10, 10, 12, 32, 10, 80],
      title=f"{ENTITY} · 异常消耗识别明细（ANO-01~05）",
      notes=["消耗倍率分母为2026-02-21~02-27前7日日均；夜间占比/G列ROI为真实公式。ANO-05本题无命中，不代表规则缺失。"])

# ---- Sheet5 调价与关停处置 ----
ws = wb.create_sheet("调价与关停处置")
headers5 = ["计划代码", "平台", "总预算CNY", "累计实际CNY", "剩余预算CNY", "消耗状态", "ROI状态", "异常类型", "处置动作", "动作类别", "出价调整", "未来消耗乘数", "判例", "矩阵", "SLA", "责任组", "决策理由"]
rows5 = []
for i, p in enumerate(PLANS, 4):
    m = METRICS[p["code"]]
    a = m["action"]
    anomaly_text = "；".join(x["type"] for x in m["anomalies"]) or "无"
    rows5.append([
        p["code"], p["platform"], money(m["budget"]), money(m["actual_cum"]),
        (f"=MAX(0,C{i}-D{i})", money(max(0.0, m["budget"] - m["actual_cum"]))),
        m["spend_label"], m["roi_label"], anomaly_text, a["action"], a["cls"], a["bid_adj"], a["multiplier"],
        a["precedent"], a["matrix"], a["sla"], a["owner"], a["reason"],
    ])
table(ws, 1, headers5, rows5,
      fmts={3: CNY, 4: CNY, 5: CNY, 12: NUM2},
      widths=[16, 12, 14, 14, 14, 17, 12, 26, 54, 10, 16, 13, 18, 16, 20, 14, 48],
      title=f"{ENTITY} · 调价/关停/恢复/诊断处置清单",
      notes=[f"处置汇总：调价{price_adjust_count}个、关停{shutdown_count}个、非维持动作{nonmaintain_action_count}个；剩余预算E列为公式，关停释放口径另按REALLOC-01进入重配池。"])

# ---- Sheet6 预算执行偏差分析 ----
ws = wb.create_sheet("预算执行偏差分析")
headers6 = ["平台", "计划数", "总预算CNY", "累计计划CNY", "累计实际CNY", "偏差金额CNY", "偏差率", "累计ROI", "干预前预测CNY", "预测偏差CNY", "干预后预测CNY", "干预后偏差CNY", "执行结论"]
platform_order = ["天猫", "京东", "抖音", "拼多多", "小红书", "微信广告", "快手"]
rows6 = []
for i, platform in enumerate(platform_order, 4):
    x = PLATFORM_SUMMARY[platform]
    conclusion = "偏快" if x["variance_amt"] > 0 else "偏慢"
    rows6.append([
        platform, x["plans"], money(x["budget"]), money(x["planned_cum"]), money(x["actual_cum"]),
        (f"=E{i}-D{i}", money(x["variance_amt"])),
        (f"=E{i}/D{i}-1", round(x["variance_rate"], 6)),
        round(x["cum_roi"], 4), money(x["forecast_total"]),
        (f"=I{i}-C{i}", money(x["forecast_deviation"])),
        money(x["adjusted_forecast_total"]),
        (f"=K{i}-C{i}", money(x["adjusted_deviation"])), conclusion,
    ])
tr6 = 4 + len(rows6)
rows6.append(["合计", len(PLANS), money(TOTALS["budget"]), money(TOTALS["planned_cum"]), money(TOTALS["actual_cum"]),
              (f"=E{tr6}-D{tr6}", money(TOTALS["variance_amt"])),
              (f"=E{tr6}/D{tr6}-1", round(TOTALS["variance_rate"], 6)),
              round(TOTALS["cum_roi"], 4), money(TOTALS["forecast_total"]),
              (f"=I{tr6}-C{tr6}", money(TOTALS["forecast_deviation"])),
              money(TOTALS["adjusted_forecast_total"]),
              (f"=K{tr6}-C{tr6}", money(TOTALS["adjusted_forecast_deviation"])),
              "总体偏快需控量"])
last6 = table(ws, 1, headers6, rows6,
      fmts={3: CNY, 4: CNY, 5: CNY, 6: CNY, 7: PCT1, 8: NUM2, 9: CNY, 10: CNY, 11: CNY, 12: CNY},
      widths=[13, 9, 14, 15, 15, 14, 11, 10, 15, 14, 15, 15, 16],
      title=f"{ENTITY} · 预算执行偏差分析（平台汇总）",
      notes=["干预前预测=累计实际+滚动7日单位权重消耗×剩余权重；干预后预测按处置乘数修正。"],
      bold_last=True)
# 重配表
rr = last6 + 3
ws.cell(row=rr, column=1, value=f"{ENTITY} · 关停预算释放与重配").font = SECT_FONT
rr += 2
re_headers = ["类型", "计划代码", "金额CNY", "口径"]
re_rows = []
for m in shutdown_plans:
    re_rows.append(["释放", m["code"], money(m["released_budget"]), "关停计划未消耗预算"])
for m in receiver_candidates:
    re_rows.append(["承接", m["code"], money(m["reallocated_in"]), "优效欠速且无异常，上限20%"])
re_rows.append(["机动金", "—", money(reserve_after_realloc), "释放预算中未强制分配部分"])
for c, h in enumerate(re_headers, 1):
    put(ws, rr, c, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(re_rows, 1):
    for c, v in enumerate(row, 1):
        put(ws, rr + ri, c, v, fmt=CNY if c == 3 else None)
autowidth(ws, [13, 9, 14, 15, 15, 14, 11, 10, 15, 14, 15, 15, 16])
wrap_all(ws)

# ---- Sheet7 复算口径与审计索引 ----
ws = wb.create_sheet("复算口径与审计索引")
audit_rows = [
    ["输入-计划配置", "附件01/计划配置清单", "12个计划、总预算、目标ROI、出价方式、责任组", "全部输出按计划代码连接"],
    ["输入-日度明细", "附件02/计划日明细", "2026-02-20~02-28计划×日计划消耗/实际消耗/GMV/订单", "累计消耗、ROI、激增/骤停均由此复算"],
    ["输入-分时明细", "附件03/分时明细", "业务日24小时消耗/GMV", "夜间异常、夜间ROI由此复算"],
    ["规则-双轨", "附件04/双轨预警规则", "MON-01~08", "消耗进度与ROI状态唯一判定来源"],
    ["规则-异常", "附件04/异常识别规则", "ANO-01~05", "激增/骤停/夜间/前耗/无效消耗判定"],
    ["规则-处置", "附件04/处置矩阵+附件05/判例库", "ACT-01~08+CASE-01~08", "调价幅度、关停、恢复、诊断动作的判例锚点"],
    ["输出-进度", "deliverable/消耗进度监控", "F/G/H/I/J列公式", "公式缓存值与stats.json一致"],
    ["输出-ROI", "deliverable/ROI双轨预警", "F/G/J/K列公式", "滚动7日与当日ROI复算"],
    ["输出-异常", "deliverable/异常消耗识别", "E/F/I/K/M列公式", "异常证据链"],
    ["输出-预算", "deliverable/预算执行偏差分析", "F/G/J/L列公式", "干预前/后预算偏差"],
]
table(ws, 1,
      ["审计环节", "位置", "内容", "复算用途"],
      audit_rows,
      widths=[18, 38, 66, 56],
      title=f"{ENTITY} · 复算口径与审计索引",
      notes=[f"关键计数：监控计划{len(PLANS)}个、双轨预警触发{warning_trigger_count}条、异常命中{anomaly_hit_count}条、调价{price_adjust_count}个、关停{shutdown_count}个。全部数字同步写入tmp/stats.json。"])
DELIVERABLE_FORMULA_COUNT = len(FORMULA_CACHE)
DELIVERABLE_NAME = "春季拉拉裤焕新广告投放日度消耗监控与预算执行偏差分析报告.xlsx"
save_with_cache(wb, os.path.join(DEL, DELIVERABLE_NAME))
print("deliverable done")

# ============================================================
# 十二、stats.json（全部关键数字自洽证据）
# ============================================================
def r2(x):
    return round(float(x), 2)


def r4(x):
    return round(float(x), 4)


stats = dict(
    tid=TID,
    scenario=f"{ENTITY}{CAMPAIGN}日度消耗监控",
    monitor_time=MONITOR_TIME,
    biz_date=BIZ_DATE.isoformat(),
    flight=dict(start=FLIGHT_START.isoformat(), end=FLIGHT_END.isoformat(), days=len(FLIGHT),
                elapsed_days=ELAPSED_DAYS, remaining_days=len(FUTURE), total_weight=round(TOTAL_WEIGHT, 4),
                elapsed_weight=round(ELAPSED_WEIGHT, 4), future_weight=round(FUTURE_WEIGHT, 4),
                planned_progress=round(PLANNED_PROGRESS, 6)),
    inputs=dict(
        plan_count=len(PLANS), platform_count=len(PLATFORM_SUMMARY), total_budget=r2(TOTAL_BUDGET),
        plans=[dict(code=p["code"], name=p["name"], platform=p["platform"], objective=p["objective"],
                    budget=r2(p["budget"]), target_roi=p["target_roi"], pace_bias=p["pace_bias"], roi_bias=p["roi_bias"]) for p in PLANS],
        weights=[dict(date=x["iso"], weight=x["weight"]) for x in FLIGHT],
        dual_rules=[list(x) for x in DUAL_RULES], anomaly_rules=[list(x) for x in ANOMALY_RULES],
        action_matrix=[list(x) for x in ACTION_MATRIX], realloc_rules=[list(x) for x in REALLOC_RULES],
    ),
    summary=dict(
        total_budget=r2(TOTALS["budget"]), planned_cum=r2(TOTALS["planned_cum"]), actual_cum=r2(TOTALS["actual_cum"]),
        variance_amt=r2(TOTALS["variance_amt"]), variance_rate=r4(TOTALS["variance_rate"]),
        spend_progress=r4(TOTALS["spend_progress"]), gmv_cum=r2(TOTALS["gmv_cum"]), cum_roi=r4(TOTALS["cum_roi"]),
        rolling_spend=r2(TOTALS["rolling_spend"]), rolling_gmv=r2(TOTALS["rolling_gmv"]), rolling_roi=r4(TOTALS["rolling_roi"]),
        current_spend=r2(TOTALS["current_spend"]), current_gmv=r2(TOTALS["current_gmv"]), current_roi=r4(TOTALS["current_roi"]),
        forecast_total=r2(TOTALS["forecast_total"]), forecast_deviation=r2(TOTALS["forecast_deviation"]),
        adjusted_forecast_total=r2(TOTALS["adjusted_forecast_total"]), adjusted_forecast_deviation=r2(TOTALS["adjusted_forecast_deviation"]),
        warning_trigger_count=warning_trigger_count, spend_warning_count=spend_warning_count, roi_warning_count=roi_warning_count,
        anomaly_hit_count=anomaly_hit_count, anomaly_plan_count=anomaly_plan_count,
        price_adjust_count=price_adjust_count, shutdown_count=shutdown_count,
        price_or_shutdown_count=price_adjust_count + shutdown_count,
        nonmaintain_action_count=nonmaintain_action_count,
        released_total=r2(released_total), reallocated_total=r2(reallocated_total), reserve_after_realloc=r2(reserve_after_realloc),
        deliverable_formula_cells=DELIVERABLE_FORMULA_COUNT, deliverable_sheet_count=7,
    ),
    plans=[dict(
        code=m["code"], name=m["name"], platform=m["platform"], budget=r2(m["budget"]), target_roi=m["target_roi"],
        planned_cum=r2(m["planned_cum"]), actual_cum=r2(m["actual_cum"]), gmv_cum=r2(m["gmv_cum"]),
        spend_progress=r4(m["spend_progress"]), pace_ratio=r4(m["pace_ratio"]), variance_amt=r2(m["variance_amt"]),
        variance_pp=r4(m["variance_pp"]), spend_status=m["spend_status"], spend_label=m["spend_label"],
        rolling_spend=r2(m["rolling_spend"]), rolling_gmv=r2(m["rolling_gmv"]), rolling_roi=r4(m["rolling_roi"]),
        rolling_ratio=r4(m["rolling_ratio"]), current_spend=r2(m["current_spend"]), current_gmv=r2(m["current_gmv"]),
        current_roi=r4(m["current_roi"]), current_ratio=r4(m["current_ratio"]), roi_status=m["roi_status"], roi_label=m["roi_label"],
        consecutive_red=m["consecutive_red"], prior7_avg_spend=r2(m["prior7_avg_spend"]), surge_ratio=r4(m["surge_ratio"]),
        surge_delta=r2(m["surge_delta"]), night_spend=r2(m["night_spend"]), night_share=r4(m["night_share"]),
        night_roi=r4(m["night_roi"]), nonnight_roi=r4(m["nonnight_roi"]), night_roi_ratio=r4(m["night_roi_ratio"]),
        warnings=m["warnings"], anomalies=m["anomalies"], forecast_total=r2(m["forecast_total"]),
        forecast_deviation=r2(m["forecast_deviation"]), depletion_date=m["depletion_date"], early_days=m["early_days"],
        action=m["action"], adjusted_forecast_total=r2(m["adjusted_forecast_total"]),
        adjusted_forecast_deviation=r2(m["adjusted_forecast_deviation"]), released_budget=r2(m["released_budget"]),
        reallocated_in=r2(m["reallocated_in"]),
    ) for m in sorted(METRICS.values(), key=lambda x: x["code"])],
    platforms=[dict(platform=x["platform"], plans=x["plans"], budget=r2(x["budget"]), planned_cum=r2(x["planned_cum"]),
                    actual_cum=r2(x["actual_cum"]), variance_amt=r2(x["variance_amt"]), variance_rate=r4(x["variance_rate"]),
                    gmv_cum=r2(x["gmv_cum"]), cum_roi=r4(x["cum_roi"]), forecast_total=r2(x["forecast_total"]),
                    forecast_deviation=r2(x["forecast_deviation"]), adjusted_forecast_total=r2(x["adjusted_forecast_total"]),
                    adjusted_deviation=r2(x["adjusted_deviation"]))
               for x in sorted(PLATFORM_SUMMARY.values(), key=lambda x: platform_order.index(x["platform"]))],
    reallocation=dict(
        released_total=r2(released_total), reallocated_total=r2(reallocated_total), reserve_after_realloc=r2(reserve_after_realloc),
        shutdowns=[dict(code=m["code"], released=r2(m["released_budget"])) for m in shutdown_plans],
        receivers=[dict(code=m["code"], cap=r2(m.get("realloc_cap", 0.0)), amount=r2(m["reallocated_in"])) for m in receiver_candidates],
    ),
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json written")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
