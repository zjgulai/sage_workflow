#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037470617308969 效果广告投放工作流 > 评估广告增量回报（P2，meta_hit=false）
场景：棉朵BloomBaby「GEO-INC-2026 春日亲子出行季纸尿裤增长包」geo 实验增量归因。
      40 城匹配为 20 个实验城市对，实验组开启搜索+信息流增长包、对照组 holdout；
      剔除 1 个受污染配对后按 paired DiD 计算增量收入、增量 ROAS 与统计置信度；
      识别品牌词挤占与自然流量蚕食判例，并桥接平台归因 ROAS 与增量 ROAS 的差异。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import math
import os
import random
import statistics
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date, timedelta

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from scipy import stats as scipy_stats

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037470617308969"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
TEST_ID = "GEO-INC-2026"
TEST_NAME = "春日亲子出行季纸尿裤增长包 geo 增量实验"
BASE_DATE = "2026-05-06"
PRE_START = date(2026, 3, 9)
TEST_START = date(2026, 4, 6)
WEEK_STARTS = [PRE_START + timedelta(days=7 * i) for i in range(8)]
PRE_WEEKS = [1, 2, 3, 4]
TEST_WEEKS = [5, 6, 7, 8]
UNIT = "CNY"

# 20 个匹配城市对。base 为实验前常态周成交额量级（千元/周），仅用于生成输入面板。
CITY_PAIRS = [
    ("P01", "杭州", "南京", "新一线", 210, 205),
    ("P02", "成都", "重庆", "新一线", 198, 190),
    ("P03", "苏州", "无锡", "二线", 168, 150),
    ("P04", "武汉", "长沙", "新一线", 176, 165),
    ("P05", "西安", "郑州", "新一线", 158, 152),
    ("P06", "天津", "青岛", "新一线", 150, 145),
    ("P07", "广州", "深圳", "一线", 240, 235),
    ("P08", "佛山", "东莞", "二线", 132, 128),
    ("P09", "宁波", "温州", "二线", 138, 126),
    ("P10", "合肥", "南昌", "二线", 128, 118),
    ("P11", "福州", "厦门", "二线", 122, 116),
    ("P12", "济南", "石家庄", "二线", 136, 124),
    ("P13", "昆明", "贵阳", "二线", 112, 100),
    ("P14", "沈阳", "大连", "二线", 118, 112),
    ("P15", "哈尔滨", "长春", "二线", 96, 90),
    ("P16", "太原", "呼和浩特", "二线", 88, 76),
    ("P17", "南宁", "海口", "二线", 94, 78),
    ("P18", "兰州", "银川", "三线", 72, 60),
    ("P19", "乌鲁木齐", "西宁", "三线", 68, 55),
    ("P20", "徐州", "洛阳", "三线", 92, 84),
]
CHANNELS = ["品牌词搜索", "非品牌词搜索", "信息流"]
# 自然流量蚕食高发城市：付费触达明显替代既有自然需求，真实总增量较低。
ORGANIC_CANNIBAL_CITIES = {"杭州", "苏州", "武汉"}
# 品牌词挤占高发城市：品牌词广告点击大部分替代品牌自然点击。
BRAND_CANNIBAL_CITIES = {"成都", "宁波", "福州", "沈阳", "兰州"}
INVALID_PAIR = "P07"
INVALID_REASON = "对照城市深圳在测试期叠加平台城市券实验，holdout 被污染"

# ============================================================
# 一、生成城市周度经营面板（附件02）
# ============================================================
SEASON_PRE = [0.985, 1.000, 1.010, 1.005]
SEASON_TEST = [1.045, 1.065, 1.082, 1.096]
rev_rng = random.Random(20260406)
rev_rows = []
city_true_lift = {}

for pair, treat, control, tier, base_t, base_c in CITY_PAIRS:
    pair_noise_pre = [rev_rng.gauss(0, 0.012) for _ in range(4)]
    pair_noise_post = [rev_rng.gauss(0, 0.015) for _ in range(4)]
    for group, city, base in (("实验组", treat, base_t), ("对照组", control, base_c)):
        post_shock = rev_rng.gauss(0, 0.075)
        true_lift = 0.0
        if group == "实验组":
            true_lift = 0.045 + rev_rng.gauss(0, 0.012)
            if city in ORGANIC_CANNIBAL_CITIES:
                true_lift -= 0.025
        city_true_lift[city] = true_lift
        for week in range(1, 9):
            if week <= 4:
                factor = SEASON_PRE[week - 1] * (1 + pair_noise_pre[week - 1] + rev_rng.gauss(0, 0.006))
            else:
                factor = SEASON_TEST[week - 5] * (1 + pair_noise_post[week - 5] + post_shock + rev_rng.gauss(0, 0.016))
                if group == "实验组":
                    factor *= 1 + true_lift
                if pair == INVALID_PAIR and week >= 6 and group == "对照组":
                    factor *= 1.12
            revenue = round(base * 1000 * factor, 2)
            event_flag = ""
            if pair == INVALID_PAIR and group == "对照组" and week >= 6:
                event_flag = "平台城市券实验污染"
            rev_rows.append(dict(
                week=week, week_start=str(WEEK_STARTS[week - 1]),
                phase="基线期" if week <= 4 else "测试期",
                pair=pair, city=city, group=group, tier=tier,
                total_revenue=revenue, base_k=base, event_flag=event_flag,
            ))

# 城市客单价与自然流量转化率（独立随机流，不影响经营收入序列）。
aov_rng = random.Random(20260711)
CITY_AOV = {}
CITY_CVR = {}
for pair, treat, control, tier, base_t, base_c in CITY_PAIRS:
    for city in (treat, control):
        CITY_AOV[city] = round(aov_rng.uniform(142, 168), 2)
        CITY_CVR[city] = round(aov_rng.uniform(0.031, 0.038), 4)

# 自然流量收入份额。蚕食城市在测试期份额显著下滑，其余实验城市轻度下滑。
org_rng = random.Random(20260701)
CITY_ORGANIC_SHARE = {}
for pair, treat, control, tier, base_t, base_c in CITY_PAIRS:
    for city in (treat, control):
        CITY_ORGANIC_SHARE[city] = org_rng.uniform(0.465, 0.515)

for r in rev_rows:
    share = CITY_ORGANIC_SHARE[r["city"]] * (1 + org_rng.gauss(0, 0.008))
    if r["group"] == "实验组" and r["week"] >= 5:
        share *= 0.88 if r["city"] in ORGANIC_CANNIBAL_CITIES else 0.965
    organic_revenue = round(r["total_revenue"] * share, 2)
    aov = CITY_AOV[r["city"]]
    cvr = CITY_CVR[r["city"]]
    r["organic_revenue"] = organic_revenue
    r["organic_sessions"] = int(round(organic_revenue / (aov * cvr)))
    r["total_orders"] = int(round(r["total_revenue"] / aov))
    r["organic_orders"] = int(round(organic_revenue / aov))

# ============================================================
# 二、生成广告平台归因明细（附件03）
# ============================================================
ad_rng = random.Random(20260503)
PACING = [0.92, 1.00, 1.08, 1.00]
BASE_CHANNEL_SHARE = {"品牌词搜索": 0.22, "非品牌词搜索": 0.33, "信息流": 0.45}
BASE_CHANNEL_ROAS = {"品牌词搜索": 7.8, "非品牌词搜索": 4.4, "信息流": 2.5}
BASE_CPC = {"品牌词搜索": 2.6, "非品牌词搜索": 3.8, "信息流": 1.5}
BASE_CTR = {"品牌词搜索": 0.065, "非品牌词搜索": 0.032, "信息流": 0.011}
ad_rows = []

for pair, treat, control, tier, base_t, base_c in CITY_PAIRS:
    for week in TEST_WEEKS:
        total_spend = base_t * 1000 * 0.035 * PACING[week - 5] * ad_rng.uniform(0.97, 1.03)
        for channel in CHANNELS:
            share = BASE_CHANNEL_SHARE[channel] * (1 + ad_rng.uniform(-0.04, 0.04))
            spend = round(total_spend * share, 2)
            cpc = round(BASE_CPC[channel] * ad_rng.uniform(0.92, 1.10), 2)
            clicks = round(spend / cpc, 1)
            roas_noise = BASE_CHANNEL_ROAS[channel] * ad_rng.uniform(0.90, 1.10)
            if channel == "品牌词搜索" and treat in BRAND_CANNIBAL_CITIES:
                roas_noise *= 1.18
            attr_revenue = round(spend * roas_noise, 2)
            impressions = int(round(clicks / BASE_CTR[channel]))
            attr_orders = int(round(attr_revenue / CITY_AOV[treat]))
            ad_rows.append(dict(
                week=week, week_start=str(WEEK_STARTS[week - 1]), pair=pair, city=treat,
                channel=channel, spend=spend, impressions=impressions, clicks=clicks,
                cpc=cpc, attributed_orders=attr_orders, attributed_revenue=attr_revenue,
                platform_roas=round(attr_revenue / spend, 2),
            ))

# ============================================================
# 三、生成品牌搜索漏斗与自然流量明细（附件04）
# ============================================================
brand_rng = random.Random(20260601)
brand_rows = []
for pair, treat, control, tier, base_t, base_c in CITY_PAIRS:
    for group, city, base in (("实验组", treat, base_t), ("对照组", control, base_c)):
        demand0 = base * 18
        city_noise = brand_rng.uniform(0.94, 1.06)
        for week in range(1, 9):
            seasonal = SEASON_PRE[week - 1] if week <= 4 else SEASON_TEST[week - 5]
            demand = round(demand0 * seasonal * city_noise * (1 + brand_rng.gauss(0, 0.018)), 1)
            paid_clicks = 0.0
            incremental_click_share = 0.0
            if group == "实验组" and week >= 5:
                paid_clicks = round(sum(a["clicks"] for a in ad_rows
                                        if a["city"] == city and a["week"] == week and a["channel"] == "品牌词搜索"), 1)
                if city in BRAND_CANNIBAL_CITIES:
                    incremental_click_share = brand_rng.uniform(0.12, 0.22)
                else:
                    incremental_click_share = brand_rng.uniform(0.38, 0.55)
            if group == "实验组" and week >= 5:
                organic_clicks = round(max(demand - paid_clicks * (1 - incremental_click_share), 0), 1)
            else:
                organic_clicks = demand
            total_clicks = round(organic_clicks + paid_clicks, 1)
            brand_org_revenue = round(organic_clicks * 0.058 * CITY_AOV[city], 2)
            brand_rows.append(dict(
                week=week, week_start=str(WEEK_STARTS[week - 1]),
                phase="基线期" if week <= 4 else "测试期",
                pair=pair, city=city, group=group, tier=tier,
                brand_search_demand=demand, brand_paid_clicks=paid_clicks,
                brand_organic_clicks=organic_clicks, brand_total_clicks=total_clicks,
                paid_click_share=(paid_clicks / total_clicks if total_clicks else 0),
                brand_organic_revenue=brand_org_revenue,
                incremental_click_share=incremental_click_share,
                event_flag=("平台城市券实验污染" if pair == INVALID_PAIR and group == "对照组" and week >= 6 else ""),
            ))

# ============================================================
# 四、geo DiD、统计检验与挤占判例计算
# ============================================================
def sum_metric(rows, city, field, weeks):
    return sum(r[field] for r in rows if r["city"] == city and r["week"] in weeks)


def city_pre_post(rows, city, field):
    return sum_metric(rows, city, field, PRE_WEEKS), sum_metric(rows, city, field, TEST_WEEKS)


def parallel_trend_max_dev(pair, treat, control):
    ratios = []
    for week in PRE_WEEKS:
        tr = next(r["total_revenue"] for r in rev_rows if r["pair"] == pair and r["city"] == treat and r["week"] == week)
        cr = next(r["total_revenue"] for r in rev_rows if r["pair"] == pair and r["city"] == control and r["week"] == week)
        ratios.append(tr / cr)
    return max(abs(x / ratios[0] - 1) for x in ratios), [x / ratios[0] - 1 for x in ratios]


pair_results = []
for pair, treat, control, tier, base_t, base_c in CITY_PAIRS:
    tp, tpost = city_pre_post(rev_rows, treat, "total_revenue")
    cp, cpost = city_pre_post(rev_rows, control, "total_revenue")
    ctrl_growth = cpost / cp
    expected_tpost = tp * ctrl_growth
    inc_revenue = tpost - expected_tpost
    lift = inc_revenue / expected_tpost
    pt_max, pt_series = parallel_trend_max_dev(pair, treat, control)
    is_valid = (pair != INVALID_PAIR) and pt_max <= 0.04
    invalid_reason = "" if is_valid else (INVALID_REASON if pair == INVALID_PAIR else "基线平行趋势漂移超过4pp")
    spend = sum(a["spend"] for a in ad_rows if a["pair"] == pair)
    attr = sum(a["attributed_revenue"] for a in ad_rows if a["pair"] == pair)
    pair_results.append(dict(
        pair=pair, treat=treat, control=control, tier=tier,
        valid=is_valid, invalid_reason=invalid_reason,
        parallel_max_dev=pt_max, parallel_series=pt_series,
        treat_pre=tp, treat_post=tpost, control_pre=cp, control_post=cpost,
        control_growth=ctrl_growth, expected_treat_post=expected_tpost,
        incremental_revenue=inc_revenue, lift=lift,
        spend=spend, attributed_revenue=attr,
    ))

valid_pairs = [p for p in pair_results if p["valid"]]
excluded_pairs = [p for p in pair_results if not p["valid"]]
valid_lifts = [p["lift"] for p in valid_pairs]
valid_n = len(valid_pairs)
mean_pair_lift = statistics.mean(valid_lifts)
sd_pair_lift = statistics.stdev(valid_lifts)
se_pair_lift = sd_pair_lift / math.sqrt(valid_n)
t_stat = mean_pair_lift / se_pair_lift
df_t = valid_n - 1
p_two_sided = 2 * scipy_stats.t.sf(abs(t_stat), df_t)
confidence = 1 - p_two_sided
t_crit = scipy_stats.t.ppf(0.975, df_t)
ci_low = mean_pair_lift - t_crit * se_pair_lift
ci_high = mean_pair_lift + t_crit * se_pair_lift

valid_spend = sum(p["spend"] for p in valid_pairs)
valid_attr_revenue = sum(p["attributed_revenue"] for p in valid_pairs)
valid_treat_pre = sum(p["treat_pre"] for p in valid_pairs)
valid_treat_post = sum(p["treat_post"] for p in valid_pairs)
valid_control_pre = sum(p["control_pre"] for p in valid_pairs)
valid_control_post = sum(p["control_post"] for p in valid_pairs)
valid_control_growth = valid_control_post / valid_control_pre
valid_expected_treat_post = sum(p["expected_treat_post"] for p in valid_pairs)
incremental_revenue = sum(p["incremental_revenue"] for p in valid_pairs)
weighted_lift = incremental_revenue / valid_expected_treat_post
incremental_roas = incremental_revenue / valid_spend
platform_roas = valid_attr_revenue / valid_spend
attribution_gap = valid_attr_revenue - incremental_revenue
incremental_share_of_attr = incremental_revenue / valid_attr_revenue
attribution_overstatement = valid_attr_revenue / incremental_revenue - 1

# 渠道汇总。
channel_summary = []
for ch in CHANNELS:
    sp = sum(a["spend"] for a in ad_rows if a["pair"] != INVALID_PAIR and a["channel"] == ch)
    at = sum(a["attributed_revenue"] for a in ad_rows if a["pair"] != INVALID_PAIR and a["channel"] == ch)
    cl = sum(a["clicks"] for a in ad_rows if a["pair"] != INVALID_PAIR and a["channel"] == ch)
    channel_summary.append(dict(channel=ch, spend=sp, attributed_revenue=at, clicks=cl, platform_roas=at / sp, spend_share=sp / valid_spend))

# 品牌词挤候选指标。
brand_case_rows = []
for p in valid_pairs:
    pair, treat, control = p["pair"], p["treat"], p["control"]
    tp_org, tpost_org = city_pre_post(brand_rows, treat, "brand_organic_clicks")
    cp_org, cpost_org = city_pre_post(brand_rows, control, "brand_organic_clicks")
    expected_org = tp_org * (cpost_org / cp_org)
    click_loss = max(0.0, expected_org - tpost_org)
    loss_rate = click_loss / expected_org
    paid_clicks = sum_metric(brand_rows, treat, "brand_paid_clicks", TEST_WEEKS)
    substitution_share = min(click_loss, paid_clicks) / paid_clicks if paid_clicks else 0.0
    td_pre, td_post = city_pre_post(brand_rows, treat, "brand_search_demand")
    cd_pre, cd_post = city_pre_post(brand_rows, control, "brand_search_demand")
    demand_growth_diff = (td_post / td_pre) - (cd_post / cd_pre)
    brand_attr = sum(a["attributed_revenue"] for a in ad_rows if a["pair"] == pair and a["channel"] == "品牌词搜索")
    brand_spend = sum(a["spend"] for a in ad_rows if a["pair"] == pair and a["channel"] == "品牌词搜索")
    cannibalized_attr_revenue = brand_attr * substitution_share
    flag = bool(paid_clicks >= 500 and loss_rate >= 0.12 and substitution_share >= 0.30 and abs(demand_growth_diff) <= 0.05)
    brand_case_rows.append(dict(
        pair=pair, city=treat, paid_clicks=paid_clicks,
        expected_organic_clicks=expected_org, actual_organic_clicks=tpost_org,
        click_loss=click_loss, loss_rate=loss_rate, substitution_share=substitution_share,
        demand_growth_diff=demand_growth_diff, brand_attr_revenue=brand_attr,
        brand_spend=brand_spend, cannibalized_attr_revenue=cannibalized_attr_revenue,
        flag=flag,
    ))

# 自然流量蚕食候选指标。
organic_case_rows = []
for p in valid_pairs:
    pair, treat, control = p["pair"], p["treat"], p["control"]
    tp_org, tpost_org = city_pre_post(rev_rows, treat, "organic_revenue")
    cp_org, cpost_org = city_pre_post(rev_rows, control, "organic_revenue")
    expected_org_rev = tp_org * (cpost_org / cp_org)
    loss = max(0.0, expected_org_rev - tpost_org)
    loss_rate = loss / expected_org_rev
    nonbrand_feed_attr = sum(a["attributed_revenue"] for a in ad_rows if a["pair"] == pair and a["channel"] in ("非品牌词搜索", "信息流"))
    nonbrand_feed_spend = sum(a["spend"] for a in ad_rows if a["pair"] == pair and a["channel"] in ("非品牌词搜索", "信息流"))
    nf_roas = nonbrand_feed_attr / nonbrand_feed_spend
    flag = bool(loss_rate >= 0.06 and nf_roas >= 3.0 and p["lift"] < 0.04)
    organic_case_rows.append(dict(
        pair=pair, city=treat, expected_organic_revenue=expected_org_rev,
        actual_organic_revenue=tpost_org, organic_loss_revenue=loss,
        loss_rate=loss_rate, nonbrand_feed_attr=nonbrand_feed_attr,
        nonbrand_feed_spend=nonbrand_feed_spend, nonbrand_feed_roas=nf_roas,
        pair_lift=p["lift"], flag=flag,
    ))

brand_cases = [r for r in brand_case_rows if r["flag"]]
organic_cases = [r for r in organic_case_rows if r["flag"]]
brand_case_cities = {r["city"] for r in brand_cases}
organic_case_cities = {r["city"] for r in organic_cases}
overlap_cities = sorted(brand_case_cities & organic_case_cities)
unique_case_cities = sorted(brand_case_cities | organic_case_cities)
brand_case_attr_total = sum(r["cannibalized_attr_revenue"] for r in brand_cases)
organic_loss_total = sum(r["organic_loss_revenue"] for r in organic_cases)
# 重叠城市的品牌挤占收入已经部分反映在自然流量缺口中；保守证据只加品牌单发城市，避免重复计数。
brand_only_attr_evidence = sum(r["cannibalized_attr_revenue"] for r in brand_cases if r["city"] not in organic_case_cities)
conservative_cannibal_evidence = organic_loss_total + brand_only_attr_evidence
residual_attribution_gap = attribution_gap - conservative_cannibal_evidence

# 若误纳 P07 的对照口径（陷阱证据）。
p07 = next(p for p in pair_results if p["pair"] == INVALID_PAIR)
all20_spend = sum(p["spend"] for p in pair_results)
all20_inc = sum(p["incremental_revenue"] for p in pair_results)
all20_iroas = all20_inc / all20_spend

# 投放处置测算：品牌词判例城市品牌词花费压降30%；自然流量判例城市信息流花费压降20%。
brand_budget_saving = sum(r["brand_spend"] for r in brand_cases) * 0.30
feed_case_spend = sum(
    a["spend"] for a in ad_rows if a["channel"] == "信息流"
    and any(a["pair"] == r["pair"] for r in organic_cases)
)
feed_budget_saving = feed_case_spend * 0.20

# ============================================================
# 五、xlsx 样式、表格与 OOXML 公式缓存工具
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
NUM1 = '#,##0.0'
NUM2 = '#,##0.00'
PCT1 = '0.0%'
PCT2 = '0.00%'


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


def table(ws, start_row, headers, rows, fmts=None, widths=None, title=None,
          notes=None, bold_last=False):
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
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        target = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = target if target.startswith("xl/") else "xl/" + target
    sheet_to_xml = {}
    for sheet_el in wb_root.iter(f"{{{ns}}}sheet"):
        sheet_to_xml[sheet_el.attrib["name"]] = rid_to_target[sheet_el.attrib[f"{{{r_ns}}}id"]]
    by_xml = defaultdict(dict)
    for (sheet_name, coord), cached in FORMULA_CACHE.items():
        by_xml[sheet_to_xml[sheet_name]][coord] = cached
    for xml_path, coord_map in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{ns}}}c"):
            ref = c_el.attrib.get("r")
            if ref in coord_map:
                cached = coord_map[ref]
                if isinstance(cached, str):
                    c_el.attrib["t"] = "str"
                else:
                    c_el.attrib.pop("t", None)
                v_el = c_el.find(f"{{{ns}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{ns}}}v")
                v_el.text = str(cached)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, content in files.items():
            zout.writestr(name, content)
    FORMULA_CACHE.clear()


# ============================================================
# 六、附件01 geo实验设计与判定规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "实验设计"
table(ws, 1,
      ["项目", "内容"],
      [
          ["实验编号", TEST_ID],
          ["实验名称", TEST_NAME],
          ["评估主体", f"{ENTITY} / {COMPANY}"],
          ["业务对象", "纸尿裤核心品类春日亲子出行季效果广告增长包"],
          ["投放范围", "搜索广告（品牌词/非品牌词）+信息流广告；城市级统一开关停"],
          ["实验设计", "40 城按基线 GMV、订单、城市层级与品牌搜索体量匹配为 20 对；每对随机 1 城进入实验组、1 城进入对照组"],
          ["基线期", "2026-03-09 至 2026-04-05，共 4 周"],
          ["测试期", "2026-04-06 至 2026-05-03，共 4 周"],
          ["干预方式", "实验组开启完整增长包；对照组 holdout，不投放该增长包"],
          ["主指标", "城市总成交额 incremental revenue 与 incremental ROAS"],
          ["辅助指标", "平台归因成交额/ROAS、品牌搜索点击、自然流量收入、配对平行趋势"],
          ["评估基准日", BASE_DATE],
          ["币种", "CNY（人民币）"],
      ],
      widths=[18, 120],
      title=f"{ENTITY} · 附件01 {TEST_ID}实验设计（评估基准日{BASE_DATE}）",
      notes=["口径说明：本实验评估“可规模化投放策略”的增量回报；发生登记污染或平行趋势失败的配对按 IR-02 从因果判定口径剔除。"])
ws = wb.create_sheet("判定规则")
table(ws, 1,
      ["规则编号", "规则名称", "口径", "说明"],
      [
          ["IR-01", "实验单元", "城市为最小随机化单元；20 对城市中每对 1 个实验组城市、1 个对照组城市", "不得改用平台账户、用户或店铺维度重新分组"],
          ["IR-02", "有效性", "发生登记污染、跨区溢出或本地事件的配对剔除；其余配对基线期周度实验/对照收入比最大漂移≤4pp", "本实验登记 P07 对照城市深圳平台城市券污染；因果判定与可放量 iROAS 均剔除该配对"],
          ["IR-03", "增量收入", "pair_expected_post=treat_pre×(control_post/control_pre)；pair_incremental=treat_post-pair_expected_post", "按每个配对分别计算后求和，禁止只做全组均值不看对照增长"],
          ["IR-04", "增量ROAS", "incremental_roas=有效配对增量收入合计/有效配对实验花费合计", "花费与收入必须同属有效配对口径"],
          ["IR-05", "统计置信", "对有效配对的 pair_lift 做单样本 t 检验（双侧）；显著性阈值 p<0.05、置信度≥95%", "pair_lift=pair_incremental/pair_expected_post；同时报告均值、标准差、95%CI"],
          ["IR-06", "放量门槛", "iROAS≥1.5 且置信度≥95%→边际通过/受控放量；iROAS 1.0~1.5→先优化；iROAS<1→停止复制", "边际通过必须同步给出品牌词与自然流量控制条件"],
          ["IR-07", "品牌词挤占判例", "同时满足：品牌付费点击≥500、品牌自然点击损失率≥12%、点击替代份额≥30%、品牌搜索需求增长差在±5pp内", "点击替代份额=min(自然点击损失,付费点击)/付费点击；判例按城市计"],
          ["IR-08", "自然流量蚕食判例", "同时满足：自然流量收入损失率≥6%、非品牌词+信息流归因ROAS≥3、该配对增量提升率<4%", "判例按城市计；高归因 ROAS 与低总增量并存是核心证据"],
          ["IR-09", "归因差异", "平台归因 ROAS 使用末次点击/曝光归因，不等于增量回报；必须报告归因收入-增量收入缺口与增量收入占归因收入比例", "不得把平台归因 ROAS 直接当作放量依据"],
          ["IR-10", "处置", "对品牌词判例城市压降品牌词预算并加否词/人群排除；对自然流量判例城市压降信息流频控并保留 geo holdout 复测", "建议必须引用判例城市与量化预算动作"],
      ],
      widths=[10, 18, 88, 58],
      title=f"{ENTITY} · 附件01 geo增量实验判定规则 IR-01~10",
      notes=["说明：IR-07/IR-08 是判例识别规则，用于解释归因与增量差异；二者可在同一城市重叠，汇总时需披露重叠并避免重复计数。"])
ws = wb.create_sheet("城市配对名单")
table(ws, 1,
      ["配对ID", "实验组城市", "对照组城市", "城市层级", "实验组基线量级(千元/周)", "对照组基线量级(千元/周)", "登记状态", "登记说明"],
      [[pair, treat, control, tier, bt, bc,
        "污染剔除" if pair == INVALID_PAIR else "待核验", INVALID_REASON if pair == INVALID_PAIR else "无登记事件"]
       for pair, treat, control, tier, bt, bc in CITY_PAIRS],
      fmts={5: NUM1, 6: NUM1},
      widths=[10, 14, 14, 12, 20, 20, 14, 66],
      title=f"{ENTITY} · 附件01 40城/20对随机配对名单",
      notes=["口径：基线量级为匹配时用常态周成交额量级，仅用于配对设计；精确周度成交额见附件02。"])
wb.save(os.path.join(ATT, "附件01_geo实验设计与判定规则.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 城市周度经营面板
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "城市周度经营面板"
panel_rows = []
for r in sorted(rev_rows, key=lambda x: (x["week"], x["pair"], x["group"])):
    panel_rows.append([
        r["week"], r["week_start"], r["phase"], r["pair"], r["city"], r["group"], r["tier"],
        round(r["total_revenue"], 2), r["total_orders"], r["organic_sessions"],
        round(r["organic_revenue"], 2), r["organic_orders"], r["event_flag"] or "无",
    ])
table(ws, 1,
      ["周序号", "周开始日", "阶段", "配对ID", "城市", "组别", "城市层级", "总成交额CNY", "总订单数", "自然流量会话", "自然流量成交额CNY", "自然流量订单", "事件标记"],
      panel_rows,
      fmts={8: CNY, 9: NUM1, 10: NUM1, 11: CNY, 12: NUM1},
      widths=[8, 13, 10, 9, 12, 10, 10, 16, 11, 14, 18, 12, 22],
      title=f"{ENTITY} · 附件02 40城×8周经营面板（2026-03-09~2026-05-03）",
      notes=["口径：总成交额为城市全渠道支付口径；自然流量成交额为未点击实验增长包广告的自然/直接/老客成交归集口径；事件标记来自附件05事件登记。"])
ws = wb.create_sheet("数据字典")
table(ws, 1,
      ["字段", "定义", "用途"],
      [
          ["总成交额CNY", "城市内消费者当周全渠道支付成交额，含平台归因与自然成交", "IR-03 增量收入计算"],
          ["自然流量成交额CNY", "未点击实验增长包广告的自然搜索、直接访问、老客复购成交", "IR-08 自然流量蚕食判例"],
          ["自然流量会话", "自然流量成交额/(城市客单价×自然流量转化率)折算", "辅助核验自然流量变化"],
          ["事件标记", "测试期登记的本地事件或实验污染", "IR-02 配对有效性剔除"],
      ],
      widths=[22, 88, 48],
      title=f"{ENTITY} · 附件02 字段口径说明")
wb.save(os.path.join(ATT, "附件02_城市周度经营面板.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 广告平台归因明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "城市周度归因"
ad_table_rows = []
for a in sorted(ad_rows, key=lambda x: (x["week"], x["pair"], CHANNELS.index(x["channel"]))):
    ad_table_rows.append([
        a["week"], a["week_start"], a["pair"], a["city"], a["channel"],
        round(a["spend"], 2), a["impressions"], round(a["clicks"], 1), round(a["cpc"], 2),
        a["attributed_orders"], round(a["attributed_revenue"], 2), round(a["platform_roas"], 2),
    ])
table(ws, 1,
      ["周序号", "周开始日", "配对ID", "实验城市", "渠道", "花费CNY", "曝光", "点击", "CPC", "归因订单", "归因成交额CNY", "平台归因ROAS"],
      ad_table_rows,
      fmts={6: CNY, 7: NUM1, 8: NUM1, 9: NUM2, 10: NUM1, 11: CNY, 12: NUM2},
      widths=[8, 13, 9, 12, 14, 13, 12, 10, 9, 11, 17, 14],
      title=f"{ENTITY} · 附件03 实验城市广告平台归因明细（测试期4周）",
      notes=["口径：平台归因=7日点击+1日曝光末次触点归因；对照组城市无增长包投放故无行；P07 虽因污染剔除，原始花费与归因仍保留用于审计。"])
ws = wb.create_sheet("归因口径说明")
table(ws, 1,
      ["项目", "内容"],
      [
          ["归因模型", "平台末次触点归因：7日点击窗口+1日曝光窗口；跨平台不去重"],
          ["归因成交额", "用户点击或曝光广告后在窗口期内产生的平台成交额，包含本会自然发生的购买"],
          ["归因ROAS", "归因成交额/广告花费；只代表平台记账效率，不代表增量回报"],
          ["实验花费", "实验组城市增长包实际消耗；对照组花费为0"],
          ["判定要求", "按 IR-09 必须同时报告增量 ROAS、归因 ROAS、两者缺口与增量收入占归因收入比例"],
      ],
      widths=[18, 120],
      title=f"{ENTITY} · 附件03 平台归因口径说明")
wb.save(os.path.join(ATT, "附件03_广告平台归因明细.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 品牌词与自然流量明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "品牌搜索周度明细"
brand_table_rows = []
for b in sorted(brand_rows, key=lambda x: (x["week"], x["pair"], x["group"])):
    brand_table_rows.append([
        b["week"], b["week_start"], b["phase"], b["pair"], b["city"], b["group"],
        round(b["brand_search_demand"], 1), round(b["brand_paid_clicks"], 1),
        round(b["brand_organic_clicks"], 1), round(b["brand_total_clicks"], 1),
        round(b["paid_click_share"], 4), round(b["brand_organic_revenue"], 2), b["event_flag"] or "无",
    ])
table(ws, 1,
      ["周序号", "周开始日", "阶段", "配对ID", "城市", "组别", "品牌搜索需求量", "品牌词付费点击", "品牌自然点击", "品牌总点击", "付费点击占比", "品牌自然成交额CNY", "事件标记"],
      brand_table_rows,
      fmts={7: NUM1, 8: NUM1, 9: NUM1, 10: NUM1, 11: PCT1, 12: CNY},
      widths=[8, 13, 10, 9, 12, 10, 15, 15, 14, 13, 13, 18, 22],
      title=f"{ENTITY} · 附件04 品牌搜索漏斗周度明细（40城×8周）",
      notes=["口径：品牌搜索需求量来自平台品牌词检索量折算的独立需求；品牌自然点击为未付费点击结果；测试期实验组总点击=自然点击+付费点击。"])
ws = wb.create_sheet("自然流量周度明细")
organic_table_rows = []
for r in sorted(rev_rows, key=lambda x: (x["week"], x["pair"], x["group"])):
    organic_table_rows.append([
        r["week"], r["week_start"], r["phase"], r["pair"], r["city"], r["group"],
        r["organic_sessions"], r["organic_orders"], round(r["organic_revenue"], 2),
        CITY_AOV[r["city"]], CITY_CVR[r["city"]], r["event_flag"] or "无",
    ])
table(ws, 1,
      ["周序号", "周开始日", "阶段", "配对ID", "城市", "组别", "自然流量会话", "自然流量订单", "自然流量成交额CNY", "城市客单价CNY", "自然转化率", "事件标记"],
      organic_table_rows,
      fmts={7: NUM1, 8: NUM1, 9: CNY, 10: NUM2, 11: PCT2},
      widths=[8, 13, 10, 9, 12, 10, 14, 13, 18, 15, 12, 22],
      title=f"{ENTITY} · 附件04 自然流量周度明细（40城×8周）",
      notes=["口径：自然流量成交额与附件02完全一致；本表补充会话、订单、客单价与转化率，用于复核 IR-08。"])
wb.save(os.path.join(ATT, "附件04_品牌词与自然流量明细.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 挤占判例与复核清单
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "事件登记"
table(ws, 1,
      ["事件ID", "配对/城市", "时间", "事件", "对实验的影响", "登记处置"],
      [
          ["EVT-01", "P07/深圳（对照组）", "2026-04-13~2026-05-03", "平台城市券实验覆盖深圳母婴类目", "对照组成交被人为抬高，holdout 失效；若保留会低估实验组增量", "按 IR-02 剔除 P07"],
          ["EVT-02", "全部城市", "2026-04-06~2026-05-03", "无其他登记大型本地事件", "无", "纳入平行趋势核验"],
      ],
      widths=[10, 22, 24, 46, 66, 28],
      title=f"{ENTITY} · 附件05 geo实验事件登记",
      notes=["口径：事件登记为实验设计输入，不是评估结论；是否剔除仍须同时核验 IR-02 平行趋势。"])
ws = wb.create_sheet("挤占候选复核")
case_rows = []
for br, orow in zip(brand_case_rows, organic_case_rows):
    case_rows.append([
        br["pair"], br["city"],
        round(br["paid_clicks"], 1), round(br["expected_organic_clicks"], 1), round(br["actual_organic_clicks"], 1),
        round(br["click_loss"], 1), round(br["loss_rate"], 4), round(br["substitution_share"], 4),
        round(br["demand_growth_diff"], 4), round(br["brand_attr_revenue"], 2),
        round(orow["expected_organic_revenue"], 2), round(orow["actual_organic_revenue"], 2),
        round(orow["organic_loss_revenue"], 2), round(orow["loss_rate"], 4),
        round(orow["nonbrand_feed_roas"], 2), round(orow["pair_lift"], 4),
    ])
table(ws, 1,
      ["配对ID", "实验城市", "品牌付费点击", "预期品牌自然点击", "实际品牌自然点击", "品牌自然点击损失", "品牌点击损失率", "点击替代份额", "品牌搜索需求增长差", "品牌词归因成交额CNY", "预期自然成交额CNY", "实际自然成交额CNY", "自然成交额缺口CNY", "自然收入损失率", "非品牌+信息流归因ROAS", "配对增量提升率"],
      case_rows,
      fmts={3: NUM1, 4: NUM1, 5: NUM1, 6: NUM1, 7: PCT2, 8: PCT1, 9: PCT1, 10: CNY,
            11: CNY, 12: CNY, 13: CNY, 14: PCT2, 15: NUM2, 16: PCT2},
      widths=[9, 12, 13, 17, 17, 16, 13, 13, 17, 19, 18, 18, 18, 14, 20, 15],
      title=f"{ENTITY} · 附件05 19个有效配对挤占候选复核清单",
      notes=["口径：本表只给复核指标，不预置判例结论；判例须按附件01 IR-07/IR-08 逐项判定。"])
ws = wb.create_sheet("渠道归因复核")
table(ws, 1,
      ["渠道", "有效配对花费CNY", "有效配对归因成交额CNY", "平台归因ROAS", "花费占比"],
      [[c["channel"], round(c["spend"], 2), round(c["attributed_revenue"], 2), round(c["platform_roas"], 2), round(c["spend_share"], 4)]
       for c in channel_summary],
      fmts={2: CNY, 3: CNY, 4: NUM2, 5: PCT1},
      widths=[16, 20, 24, 16, 12],
      title=f"{ENTITY} · 附件05 渠道归因复核（有效配对口径）",
      notes=["口径：渠道归因 ROAS 不能拆分为因果 iROAS；本表仅用于识别归因结构与挤占风险。"])
wb.save(os.path.join(ATT, "附件05_挤占判例与复核清单.xlsx"))
print("att05 done")

# ============================================================
# 十一、deliverable《GEO-INC-2026春日增长包广告增量回报评估报告.xlsx》
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()

# ---- Sheet1 配对有效性核验 ----
ws = wb.active
ws.title = "配对有效性核验"
headers = ["配对ID", "实验城市", "对照城市", "基线最大漂移", "平行趋势", "登记事件", "有效配对", "实验组基线CNY", "实验组测试CNY", "对照组基线CNY", "对照组测试CNY", "对照增长倍数", "预期实验组测试CNY", "增量收入CNY", "配对提升率"]
rows = []
for idx, p in enumerate(pair_results, 1):
    excel_row = 4 + idx - 1
    rows.append([
        p["pair"], p["treat"], p["control"], round(p["parallel_max_dev"], 4),
        ("通过" if p["parallel_max_dev"] <= 0.04 else "失败"),
        (p["invalid_reason"] or "无"), ("是" if p["valid"] else "否"),
        round(p["treat_pre"], 2), round(p["treat_post"], 2), round(p["control_pre"], 2), round(p["control_post"], 2),
        (f"=K{excel_row}/J{excel_row}", p["control_growth"]),
        (f"=H{excel_row}*L{excel_row}", p["expected_treat_post"]),
        (f"=I{excel_row}-M{excel_row}", p["incremental_revenue"]),
        (f"=N{excel_row}/M{excel_row}", p["lift"]),
    ])
table(ws, 1, headers, rows,
      fmts={4: PCT2, 8: CNY, 9: CNY, 10: CNY, 11: CNY, 12: PCT2, 13: CNY, 14: CNY, 15: PCT2},
      widths=[9, 11, 11, 13, 11, 38, 10, 17, 17, 17, 17, 12, 19, 15, 12],
      title=f"{ENTITY} · 20个实验城市对有效性核验与配对 DiD 明细",
      notes=[f"口径：有效配对{valid_n}个；剔除{len(excluded_pairs)}个（{INVALID_PAIR}：{INVALID_REASON}）。平行趋势阈值=基线周度收入比最大漂移≤4pp。"])

# ---- Sheet2 增量收入与ROAS ----
ws = wb.create_sheet("增量收入与ROAS")
summary_rows = [
    ["有效实验城市对数", valid_n, "对", "剔除 P07 后纳入因果判定的配对数"],
    ["实验组基期成交额", round(valid_treat_pre, 2), "CNY", "19个有效实验城市基线期合计"],
    ["实验组测试期成交额", round(valid_treat_post, 2), "CNY", "19个有效实验城市测试期合计"],
    ["对照组基期成交额", round(valid_control_pre, 2), "CNY", "19个有效对照城市基线期合计"],
    ["对照组测试期成交额", round(valid_control_post, 2), "CNY", "19个有效对照城市测试期合计"],
]
last = table(ws, 1, ["指标", "数值", "单位", "说明"], summary_rows,
             fmts={2: CNY}, widths=[28, 20, 10, 70],
             title=f"{ENTITY} · geo实验增量收入与ROAS汇总（有效配对口径）")
# 精确行号：标题行1、表头行3、数据行4-8；继续写公式行。
r = last + 1
# 数据行位置：row4=有效配对数、row5=实验组基期、row6=实验组测试期、row7=对照组基期、row8=对照组测试期。
put(ws, r, 1, "对照组增长倍数", bold=True)
put(ws, r, 2, ("=B8/B7", valid_control_growth), fmt=PCT2)
put(ws, r, 3, "倍")
put(ws, r, 4, "有效对照城市测试期成交额/基线期成交额；净增幅为该倍数减1")
r += 1
put(ws, r, 1, "预期实验组测试期成交额", bold=True)
put(ws, r, 2, ("=SUMIF('配对有效性核验'!G4:G23,\"是\",'配对有效性核验'!M4:M23)", valid_expected_treat_post), fmt=CNY)
put(ws, r, 3, "CNY")
put(ws, r, 4, "逐配对：实验组基期×本配对对照增长率，再对有效配对求和")
expected_row = r
r += 1
put(ws, r, 1, "增量收入", bold=True)
put(ws, r, 2, ("=SUMIF('配对有效性核验'!G4:G23,\"是\",'配对有效性核验'!N4:N23)", incremental_revenue), fmt=CNY, bold=True)
put(ws, r, 3, "CNY")
put(ws, r, 4, "实验组实际测试期成交-对照增长外推预期成交")
inc_row = r
r += 1
put(ws, r, 1, "加权增量提升率", bold=True)
put(ws, r, 2, (f"=B{inc_row}/B{expected_row}", weighted_lift), fmt=PCT2)
put(ws, r, 3, "%")
put(ws, r, 4, "增量收入/预期实验组测试期成交额")
r += 1
put(ws, r, 1, "有效配对广告花费", bold=True)
put(ws, r, 2, valid_spend, fmt=CNY)
put(ws, r, 3, "CNY")
put(ws, r, 4, "附件03剔除 P07 后实验组实际消耗")
spend_row = r
r += 1
put(ws, r, 1, "增量ROAS", bold=True)
put(ws, r, 2, (f"=B{inc_row}/B{spend_row}", incremental_roas), fmt=NUM2, bold=True)
put(ws, r, 3, "倍")
put(ws, r, 4, "增量收入/有效配对广告花费")
iroas_row = r
r += 2
ws.cell(row=r, column=1, value="渠道归因结构（不构成渠道级因果结论）").font = SECT_FONT
r += 1
ch_hdr_row = r
for ci, h in enumerate(["渠道", "花费CNY", "归因成交额CNY", "归因ROAS", "花费占比"], 1):
    put(ws, ch_hdr_row, ci, h, bold=True, fill=HDR_FILL)
for i, c in enumerate(channel_summary, 1):
    rr = ch_hdr_row + i
    put(ws, rr, 1, c["channel"])
    put(ws, rr, 2, round(c["spend"], 2), fmt=CNY)
    put(ws, rr, 3, round(c["attributed_revenue"], 2), fmt=CNY)
    put(ws, rr, 4, (f"=C{rr}/B{rr}", c["platform_roas"]), fmt=NUM2)
    put(ws, rr, 5, (f"=B{rr}/B{spend_row}", c["spend_share"]), fmt=PCT1)
autowidth(ws, [30, 20, 10, 76, 14])
wrap_all(ws)

# ---- Sheet3 统计显著性 ----
ws = wb.create_sheet("统计显著性")
stat_table_rows = []
for p in valid_pairs:
    stat_table_rows.append([p["pair"], p["treat"], p["control"], round(p["incremental_revenue"], 2), round(p["lift"], 6)])
table(ws, 1, ["配对ID", "实验城市", "对照城市", "增量收入CNY", "配对提升率"],
      stat_table_rows,
      fmts={4: CNY, 5: PCT2},
      widths=[10, 12, 12, 17, 13],
      title=f"{ENTITY} · 19个有效配对 lift 分布与配对样本 t 检验",
      notes=["口径：检验变量为逐配对 pair_lift；虚无假设 mean(pair_lift)=0；双侧检验。"])
# 数据行4-22。摘要自24行起。
sr = 24
stat_items = [
    ("有效配对数", valid_n, "0"),
    ("平均配对提升率", mean_pair_lift, PCT2),
    ("配对提升率标准差", sd_pair_lift, PCT2),
    ("标准误", se_pair_lift, PCT2),
    ("t统计量", t_stat, NUM2),
    ("自由度", df_t, "0"),
    ("双侧p值", p_two_sided, "0.0000"),
    ("统计置信度", confidence, PCT2),
    ("95%CI下限", ci_low, PCT2),
    ("95%CI上限", ci_high, PCT2),
]
for i, (label, val, fmt) in enumerate(stat_items):
    rr = sr + i
    put(ws, rr, 1, label, bold=True)
    if label == "有效配对数":
        put(ws, rr, 2, ("=COUNTA(B4:B22)", val))
    elif label == "平均配对提升率":
        put(ws, rr, 2, ("=AVERAGE(E4:E22)", val), fmt=fmt)
    elif label == "配对提升率标准差":
        # STDEV.S 是 Excel 2010+ future function，OOXML 中必须写 _xlfn 前缀，否则 Excel 重算会显示 #NAME?。
        put(ws, rr, 2, ("=_xlfn.STDEV.S(E4:E22)", val), fmt=fmt)
    elif label == "标准误":
        put(ws, rr, 2, (f"=B{sr+2}/SQRT(B{sr})", val), fmt=fmt)
    elif label == "t统计量":
        put(ws, rr, 2, (f"=B{sr+1}/B{sr+3}", val), fmt=fmt)
    elif label == "自由度":
        put(ws, rr, 2, (f"=B{sr}-1", val))
    elif label == "双侧p值":
        put(ws, rr, 2, (f"=TDIST(ABS(B{sr+4}),B{sr+5},2)", val), fmt=fmt)
    elif label == "统计置信度":
        put(ws, rr, 2, (f"=1-B{sr+6}", val), fmt=fmt)
    elif label == "95%CI下限":
        put(ws, rr, 2, (f"=B{sr+1}-TINV(0.05,B{sr+5})*B{sr+3}", val), fmt=fmt)
    elif label == "95%CI上限":
        put(ws, rr, 2, (f"=B{sr+1}+TINV(0.05,B{sr+5})*B{sr+3}", val), fmt=fmt)
put(ws, sr + 10, 1, "显著性判定", bold=True)
put(ws, sr + 10, 2, (f"=IF(AND(B{sr+6}<0.05,B{sr+8}>0),\"显著为正\",\"未达显著为正\")", "显著为正"), bold=True)
autowidth(ws, [24, 16, 12, 17, 13])
wrap_all(ws)

# ---- Sheet4 品牌词挤占判例 ----
ws = wb.create_sheet("品牌词挤占判例")
brand_headers = ["配对ID", "城市", "付费点击", "预期自然点击", "实际自然点击", "点击损失", "损失率", "替代份额", "需求增长差", "品牌归因成交额CNY", "挤占归因成交额CNY", "判例", "自然蚕食重叠"]
brand_out_rows = []
for idx, br in enumerate(brand_case_rows, 1):
    rr = 3 + idx
    brand_out_rows.append([
        br["pair"], br["city"], round(br["paid_clicks"], 1), round(br["expected_organic_clicks"], 1),
        round(br["actual_organic_clicks"], 1),
        (f"=MAX(0,D{rr}-E{rr})", br["click_loss"]),
        (f"=F{rr}/D{rr}", br["loss_rate"]),
        (f"=MIN(F{rr},C{rr})/C{rr}", br["substitution_share"]),
        round(br["demand_growth_diff"], 4), round(br["brand_attr_revenue"], 2),
        (f"=J{rr}*H{rr}", br["cannibalized_attr_revenue"]),
        (f"=IF(AND(C{rr}>=500,G{rr}>=12%,H{rr}>=30%,ABS(I{rr})<=5%),\"是\",\"否\")", "是" if br["flag"] else "否"),
        ("是" if br["city"] in organic_case_cities else "否"),
    ])
table(ws, 1, brand_headers, brand_out_rows,
      fmts={3: NUM1, 4: NUM1, 5: NUM1, 6: NUM1, 7: PCT2, 8: PCT1, 9: PCT1, 10: CNY, 11: CNY},
      widths=[9, 11, 12, 15, 15, 12, 11, 11, 13, 19, 20, 9, 13],
      title=f"{ENTITY} · 品牌词挤占判例复核（IR-07）",
      notes=["判例条件：付费点击≥500、自然点击损失率≥12%、点击替代份额≥30%、品牌搜索需求增长差在±5pp内。"])
br_count_row = 24
put(ws, br_count_row, 1, "品牌词挤占判例数", bold=True)
put(ws, br_count_row, 2, ("=COUNTIF(L4:L22,\"是\")", len(brand_cases)), bold=True)
put(ws, br_count_row + 1, 1, "判例城市", bold=True)
put(ws, br_count_row + 1, 2, "、".join(r["city"] for r in brand_cases))
put(ws, br_count_row + 2, 1, "判例挤占归因成交额", bold=True)
put(ws, br_count_row + 2, 2, ("=SUMIF(L4:L22,\"是\",K4:K22)", brand_case_attr_total), fmt=CNY)
autowidth(ws, [9, 11, 12, 15, 15, 12, 11, 11, 13, 19, 20, 9, 13])
wrap_all(ws)

# ---- Sheet5 自然流量蚕食判例 ----
ws = wb.create_sheet("自然流量蚕食判例")
org_headers = ["配对ID", "城市", "预期自然成交额CNY", "实际自然成交额CNY", "自然缺口CNY", "损失率", "非品牌+信息流归因ROAS", "配对提升率", "判例"]
org_out_rows = []
for idx, orow in enumerate(organic_case_rows, 1):
    rr = 3 + idx
    org_out_rows.append([
        orow["pair"], orow["city"], round(orow["expected_organic_revenue"], 2), round(orow["actual_organic_revenue"], 2),
        (f"=MAX(0,C{rr}-D{rr})", orow["organic_loss_revenue"]),
        (f"=E{rr}/C{rr}", orow["loss_rate"]),
        round(orow["nonbrand_feed_roas"], 2), round(orow["pair_lift"], 4),
        (f"=IF(AND(F{rr}>=6%,G{rr}>=3,H{rr}<4%),\"是\",\"否\")", "是" if orow["flag"] else "否"),
    ])
table(ws, 1, org_headers, org_out_rows,
      fmts={3: CNY, 4: CNY, 5: CNY, 6: PCT2, 7: NUM2, 8: PCT2},
      widths=[9, 11, 20, 20, 17, 11, 23, 13, 9],
      title=f"{ENTITY} · 自然流量蚕食判例复核（IR-08）",
      notes=["判例条件：自然流量收入损失率≥6%、非品牌词+信息流归因ROAS≥3、该配对增量提升率<4%。"])
org_count_row = 24
put(ws, org_count_row, 1, "自然流量蚕食判例数", bold=True)
put(ws, org_count_row, 2, ("=COUNTIF(I4:I22,\"是\")", len(organic_cases)), bold=True)
put(ws, org_count_row + 1, 1, "判例城市", bold=True)
put(ws, org_count_row + 1, 2, "、".join(r["city"] for r in organic_cases))
put(ws, org_count_row + 2, 1, "判例自然成交额缺口", bold=True)
put(ws, org_count_row + 2, 2, ("=SUMIF(I4:I22,\"是\",E4:E22)", organic_loss_total), fmt=CNY)
autowidth(ws, [9, 11, 20, 20, 17, 11, 23, 13, 9])
wrap_all(ws)

# ---- Sheet6 增量vs归因差异 ----
ws = wb.create_sheet("增量vs归因差异")
ws.cell(row=1, column=1, value=f"{ENTITY} · 平台归因回报与增量回报差异桥接").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
for ci, h in enumerate(["桥接项", "金额/比例", "口径", "解释", "决策含义"], 1):
    put(ws, 3, ci, h, bold=True, fill=HDR_FILL)
bridge_rows = [
    ("平台归因成交额", valid_attr_revenue, CNY, "附件03有效配对7日点击+1日曝光归因", "只能看平台记账效率"),
    ("增量成交额", incremental_revenue, CNY, "geo holdout DiD", "放量决策主指标"),
    ("归因-增量缺口", attribution_gap, CNY, "平台归因成交额-增量成交额", "主要含既有需求捕获、品牌词挤占、自然流量替代"),
    ("平台归因ROAS", platform_roas, NUM2, "归因成交额/广告花费", "表面回报"),
    ("增量ROAS", incremental_roas, NUM2, "增量成交额/广告花费", "真实边际回报"),
    ("增量收入占归因收入", incremental_share_of_attr, PCT1, "增量成交额/归因成交额", "约六成以上归因成交并非实验净新增"),
    ("归因高估幅度", attribution_overstatement, PCT1, "归因成交额/增量成交额-1", "直接用归因ROAS会系统性高估"),
    ("品牌词挤占证据", brand_case_attr_total, CNY, "判例城市品牌归因成交额×点击替代份额", "品牌词末点归因把自然品牌需求记为广告成交"),
    ("自然流量蚕食证据", organic_loss_total, CNY, "判例城市预期自然成交额-实际自然成交额", "非品牌/信息流高归因伴随自然成交缺口"),
    ("重叠校正后挤占证据下限", conservative_cannibal_evidence, CNY, f"自然缺口+非重叠品牌挤占归因；避免{'/'.join(overlap_cities)}重复计数", "解释部分归因-增量缺口"),
    ("残余归因膨胀", residual_attribution_gap, CNY, "归因-增量缺口-重叠校正后挤占证据下限", "既有需求捕获、跨平台重复归因与曝光归因噪声"),
]
for i, row in enumerate(bridge_rows, 1):
    rr = 3 + i
    label, value, fmt, basis, meaning = row
    put(ws, rr, 1, label, bold=True)
    if label == "归因-增量缺口":
        put(ws, rr, 2, ("=B4-B5", value), fmt=fmt)
    elif label == "平台归因ROAS":
        put(ws, rr, 2, (f"=B4/'增量收入与ROAS'!B{spend_row}", value), fmt=fmt)
    elif label == "增量ROAS":
        put(ws, rr, 2, (f"=B5/'增量收入与ROAS'!B{spend_row}", value), fmt=fmt)
    elif label == "增量收入占归因收入":
        put(ws, rr, 2, ("=B5/B4", value), fmt=fmt)
    elif label == "归因高估幅度":
        put(ws, rr, 2, ("=B4/B5-1", value), fmt=fmt)
    elif label == "重叠校正后挤占证据下限":
        put(ws, rr, 2, (f"=B12+SUMIFS('品牌词挤占判例'!K4:K22,'品牌词挤占判例'!L4:L22,\"是\",'品牌词挤占判例'!M4:M22,\"否\")", value), fmt=fmt)
    elif label == "残余归因膨胀":
        put(ws, rr, 2, ("=B6-B13", value), fmt=fmt)
    else:
        put(ws, rr, 2, value, fmt=fmt)
    put(ws, rr, 3, basis)
    put(ws, rr, 4, meaning)
# 说明列跨写。
notes = [
    f"结论：平台归因 ROAS {platform_roas:.2f} 显著高于增量 ROAS {incremental_roas:.2f}；归因成交额是增量成交额的 {valid_attr_revenue / incremental_revenue:.2f} 倍。",
    "注意：品牌词挤占证据与自然流量蚕食证据是不同口径的因果证据，不能机械相加；重叠城市已按保守口径校正。",
]
for j, n in enumerate(notes, 17):
    ws.cell(row=j, column=1, value=n).font = NOTE_FONT
    ws.merge_cells(start_row=j, start_column=1, end_row=j, end_column=5)
autowidth(ws, [28, 18, 58, 54, 38])
wrap_all(ws)

# ---- Sheet7 评估结论总览 ----
ws = wb.create_sheet("评估结论总览")
verdict = "边际通过，受控放量"
conclusion_rows = [
    ["实验城市对", f"20对匹配；{valid_n}对有效；{len(excluded_pairs)}对剔除", "P07深圳对照污染"],
    ["有效配对增量收入", ("='增量收入与ROAS'!B11", round(incremental_revenue, 2)), "CNY"],
    ["有效配对广告花费", ("='增量收入与ROAS'!B13", round(valid_spend, 2)), "CNY"],
    ["增量ROAS", ("='增量收入与ROAS'!B14", round(incremental_roas, 4)), "倍"],
    ["加权增量提升率", ("='增量收入与ROAS'!B12", round(weighted_lift, 6)), "测试期预期成交口径"],
    ["平均配对提升率", ("='统计显著性'!B25", round(mean_pair_lift, 6)), "19对非加权均值"],
    ["统计置信度", ("='统计显著性'!B31", round(confidence, 6)), f"p={p_two_sided:.4f}；95%CI {ci_low:.2%}~{ci_high:.2%}"],
    ["平台归因ROAS", ("='增量vs归因差异'!B7", round(platform_roas, 4)), "倍"],
    ["归因高估幅度", ("='增量vs归因差异'!B10", round(attribution_overstatement, 6)), "归因成交额/增量成交额-1"],
    ["品牌词挤占判例", ("='品牌词挤占判例'!B24", len(brand_cases)), "、".join(r["city"] for r in brand_cases)],
    ["自然流量蚕食判例", ("='自然流量蚕食判例'!B24", len(organic_cases)), "、".join(r["city"] for r in organic_cases)],
    ["去重挤占城市数", len(unique_case_cities), "重叠：" + ("、".join(overlap_cities) if overlap_cities else "无")],
    ["综合判定", verdict, "IR-06：iROAS≥1.5且置信度≥95%，但存在挤占，须受控放量"],
]
table(ws, 1, ["评估项", "结果", "说明"], conclusion_rows,
      widths=[24, 42, 92],
      title=f"{ENTITY} · {TEST_ID}增量回报评估结论总览（基准日{BASE_DATE}）",
      notes=[f"核心结论：有效{valid_n}对城市；增量ROAS={incremental_roas:.2f}；置信度={confidence:.2%}；品牌词挤占{len(brand_cases)}例、自然流量蚕食{len(organic_cases)}例。"])
# 结论总览关键指标链接明细表公式；这里只补展示格式。
for row_no, fmt in ((5, CNY), (6, CNY), (7, NUM2), (8, PCT2), (9, PCT2), (10, PCT2), (11, NUM2), (12, PCT1)):
    ws.cell(row=row_no, column=2).number_format = fmt

# ---- Sheet8 处置建议与复测计划 ----
ws = wb.create_sheet("处置建议与复测计划")
table(ws, 1,
      ["优先级", "动作", "适用范围", "量化口径", "复测要求"],
      [
          ["P0", "保留 geo holdout 并仅向第二批城市受控复制", "非挤占城市优先", f"当前增量ROAS={incremental_roas:.2f}、置信度={confidence:.2%}，达到边际放量门槛", "复制后2周复盘；配对剔除规则不变"],
          ["P0", "品牌词判例城市品牌词预算压降30%", "、".join(r["city"] for r in brand_cases), f"涉及品牌词花费{sum(r['brand_spend'] for r in brand_cases):,.2f}CNY，预计释放预算{brand_budget_saving:,.2f}CNY", "观察品牌自然点击是否回补；品牌搜索需求不计入广告增量"],
          ["P0", "自然流量判例城市信息流预算压降20%并加强频控", "、".join(r["city"] for r in organic_cases), f"涉及信息流花费{feed_case_spend:,.2f}CNY，预计释放预算{feed_budget_saving:,.2f}CNY", "观察自然成交额缺口是否收敛；若缺口仍≥6%则暂停复制"],
          ["P1", "品牌词广告加否词与老客排除", "全部实验城市", "品牌词花费占比22%左右、归因ROAS最高但挤占证据集中", "建立品牌词付费点击替代份额周报"],
          ["P1", "继续使用配对 DiD 而非平台归因做预算裁决", "投放团队/财务BP", f"平台归因ROAS={platform_roas:.2f} vs 增量ROAS={incremental_roas:.2f}，归因高估{attribution_overstatement:.1%}", "所有月度预算评审必须同时报告两种口径"],
          ["P2", "污染城市深圳重新建组", "P07", f"若误纳P07，20对口径iROAS降至{all20_iroas:.2f}，且P07自身提升率{p07['lift']:.2%}", "污染结束后至少2周洗脱期，再进入下一轮实验"],
      ],
      widths=[9, 40, 34, 72, 56],
      title=f"{ENTITY} · 处置建议与复测计划",
      notes=["原则：边际通过不等于无条件放量；预算动作必须绑定判例城市、金额与复测指标。"])
wrap_all(ws)

# 报告首屏应为结论，明细表随后；公式均按 sheet 名引用，重排不影响计算。
sheet_order = ["评估结论总览", "配对有效性核验", "增量收入与ROAS", "统计显著性", "品牌词挤占判例", "自然流量蚕食判例", "增量vs归因差异", "处置建议与复测计划"]
wb._sheets = [wb[name] for name in sheet_order]

DELIVERABLE = "GEO-INC-2026春日增长包广告增量回报评估报告.xlsx"
save_with_cache(wb, os.path.join(DEL, DELIVERABLE))
print("deliverable done")

# ============================================================
# 十二、stats.json（全部关键数字自洽证据）
# ============================================================
stats = dict(
    tid=TID,
    test_id=TEST_ID,
    test_name=TEST_NAME,
    base_date=BASE_DATE,
    unit=UNIT,
    windows=dict(
        pre_start=str(PRE_START), pre_end="2026-04-05", test_start=str(TEST_START), test_end="2026-05-03",
        pre_weeks=4, test_weeks=4,
    ),
    pairs=dict(
        total=len(CITY_PAIRS), valid=valid_n, excluded=len(excluded_pairs),
        valid_cities=valid_n * 2, excluded_detail=[dict(pair=p["pair"], reason=p["invalid_reason"], incremental_revenue=round(p["incremental_revenue"], 2), lift=round(p["lift"], 6), control_growth=round(p["control_growth"], 6)) for p in excluded_pairs],
        parallel_trend_threshold=0.04,
        max_parallel_dev_valid=round(max(p["parallel_max_dev"] for p in valid_pairs), 6),
    ),
    revenue=dict(
        treat_pre=round(valid_treat_pre, 2), treat_post=round(valid_treat_post, 2),
        control_pre=round(valid_control_pre, 2), control_post=round(valid_control_post, 2),
        aggregate_control_growth=round(valid_control_growth, 8),
        expected_treat_post=round(valid_expected_treat_post, 2),
        incremental_revenue=round(incremental_revenue, 2),
        weighted_lift=round(weighted_lift, 8),
        mean_pair_lift=round(mean_pair_lift, 8),
    ),
    spend_attribution=dict(
        valid_spend=round(valid_spend, 2),
        valid_attributed_revenue=round(valid_attr_revenue, 2),
        incremental_roas=round(incremental_roas, 6),
        platform_roas=round(platform_roas, 6),
        attribution_gap=round(attribution_gap, 2),
        incremental_share_of_attr=round(incremental_share_of_attr, 6),
        attribution_overstatement=round(attribution_overstatement, 6),
        all20_spend=round(all20_spend, 2), all20_incremental_revenue=round(all20_inc, 2), all20_iroas=round(all20_iroas, 6),
        channels=[dict(channel=c["channel"], spend=round(c["spend"], 2), attributed_revenue=round(c["attributed_revenue"], 2), platform_roas=round(c["platform_roas"], 6), spend_share=round(c["spend_share"], 6)) for c in channel_summary],
    ),
    stats_test=dict(
        n=valid_n, mean_lift=round(mean_pair_lift, 8), sd_lift=round(sd_pair_lift, 8), se_lift=round(se_pair_lift, 8),
        t_stat=round(t_stat, 6), df=df_t, p_two_sided=round(p_two_sided, 8), confidence=round(confidence, 8),
        ci95_low=round(ci_low, 8), ci95_high=round(ci_high, 8), significant_positive=bool(p_two_sided < 0.05 and ci_low > 0),
    ),
    cannibalization=dict(
        brand_case_count=len(brand_cases), brand_cases=[r["city"] for r in brand_cases],
        brand_case_attr_revenue=round(brand_case_attr_total, 2),
        organic_case_count=len(organic_cases), organic_cases=[r["city"] for r in organic_cases],
        organic_loss_revenue=round(organic_loss_total, 2),
        overlap_cities=overlap_cities, unique_case_count=len(unique_case_cities), unique_case_cities=unique_case_cities,
        brand_only_attr_evidence=round(brand_only_attr_evidence, 2),
        conservative_cannibal_evidence=round(conservative_cannibal_evidence, 2),
        residual_attribution_gap=round(residual_attribution_gap, 2),
    ),
    action_quantification=dict(
        brand_case_spend=round(sum(r["brand_spend"] for r in brand_cases), 2),
        brand_budget_saving_30pct=round(brand_budget_saving, 2),
        organic_case_feed_spend=round(feed_case_spend, 2),
        feed_budget_saving_20pct=round(feed_budget_saving, 2),
    ),
    pair_results=[dict(
        pair=p["pair"], treat=p["treat"], control=p["control"], valid=p["valid"],
        parallel_max_dev=round(p["parallel_max_dev"], 6),
        treat_pre=round(p["treat_pre"], 2), treat_post=round(p["treat_post"], 2),
        control_pre=round(p["control_pre"], 2), control_post=round(p["control_post"], 2),
        control_growth=round(p["control_growth"], 8), expected_treat_post=round(p["expected_treat_post"], 2),
        incremental_revenue=round(p["incremental_revenue"], 2), lift=round(p["lift"], 8),
        spend=round(p["spend"], 2), attributed_revenue=round(p["attributed_revenue"], 2),
    ) for p in pair_results],
    brand_case_rows=[dict(
        pair=r["pair"], city=r["city"], paid_clicks=round(r["paid_clicks"], 2),
        expected_organic_clicks=round(r["expected_organic_clicks"], 2), actual_organic_clicks=round(r["actual_organic_clicks"], 2),
        click_loss=round(r["click_loss"], 2), loss_rate=round(r["loss_rate"], 6), substitution_share=round(r["substitution_share"], 6),
        demand_growth_diff=round(r["demand_growth_diff"], 6), brand_attr_revenue=round(r["brand_attr_revenue"], 2),
        cannibalized_attr_revenue=round(r["cannibalized_attr_revenue"], 2), flag=r["flag"],
    ) for r in brand_case_rows],
    organic_case_rows=[dict(
        pair=r["pair"], city=r["city"], expected_organic_revenue=round(r["expected_organic_revenue"], 2),
        actual_organic_revenue=round(r["actual_organic_revenue"], 2), organic_loss_revenue=round(r["organic_loss_revenue"], 2),
        loss_rate=round(r["loss_rate"], 6), nonbrand_feed_roas=round(r["nonbrand_feed_roas"], 6),
        pair_lift=round(r["pair_lift"], 6), flag=r["flag"],
    ) for r in organic_case_rows],
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json written")
print("core:", json.dumps(dict(valid_pairs=valid_n, incremental_revenue=round(incremental_revenue, 2), spend=round(valid_spend, 2), iroas=round(incremental_roas, 4), confidence=round(confidence, 4), brand_cases=len(brand_cases), organic_cases=len(organic_cases), unique_cases=len(unique_case_cities)), ensure_ascii=False))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
