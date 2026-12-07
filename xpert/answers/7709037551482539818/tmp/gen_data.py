#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037551482539818 店铺经营计划工作流 > 制定店铺活动日历（P1，meta_hit=true）
场景：棉朵BloomBaby天猫新店 2026-04-01 开业，制定 D1~D90 冷启动爬坡活动日历。
主线：四阶段爬坡节奏 + 里程碑门禁 + 冲突/折扣/预算筛选 + GMV=UV×转化率×客单价逐环勾稽。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。所有关键数字均由明细重算。
"""
import json
import os
import sys
from datetime import date, timedelta

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037551482539818"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

START = date(2026, 4, 1)
END = START + timedelta(days=89)
TOTAL_TARGET_GMV = 3_200_000.0
TOTAL_BUDGET_CAP = 240_000.0
PLATFORM_618_START = date(2026, 5, 31)
PLATFORM_618_END = date(2026, 6, 20)
WEEKDAY_INDEX = {0: 0.96, 1: 0.98, 2: 1.00, 3: 1.02, 4: 1.05, 5: 1.08, 6: 1.04}
WEEKDAY_CN = "一二三四五六日"

PHASES = [
    {"phase": "P1", "name": "冷启动验证", "start_day": 1, "end_day": 15, "uv0": 2600, "uv1": 3400, "cr0": 0.013, "cr1": 0.016, "aov0": 178, "aov1": 184, "cohort_weight": 0.08, "season_index": 0.92, "bench_cr": 0.016, "bench_aov": 185, "budget_envelope": 48000, "season_note": "4月上旬非母婴高峰，开业权重已含在基准曲线"},
    {"phase": "P2", "name": "转化修复", "start_day": 16, "end_day": 30, "uv0": 3600, "uv1": 4800, "cr0": 0.017, "cr1": 0.019, "aov0": 186, "aov1": 192, "cohort_weight": 0.10, "season_index": 0.88, "bench_cr": 0.019, "bench_aov": 195, "budget_envelope": 25000, "season_note": "4月下旬开业后低谷，重点做评价与转化修复"},
    {"phase": "P3", "name": "放量爬坡", "start_day": 31, "end_day": 60, "uv0": 5000, "uv1": 6800, "cr0": 0.020, "cr1": 0.023, "aov0": 194, "aov1": 204, "cohort_weight": 0.32, "season_index": 1.04, "bench_cr": 0.022, "bench_aov": 205, "budget_envelope": 75000, "season_note": "五一/母亲节/520/六一预热叠加"},
    {"phase": "P4", "name": "大促冲刺", "start_day": 61, "end_day": 90, "uv0": 7000, "uv1": 8200, "cr0": 0.024, "cr1": 0.028, "aov0": 206, "aov1": 220, "cohort_weight": 0.50, "season_index": 1.08, "bench_cr": 0.026, "bench_aov": 215, "budget_envelope": 92000, "season_note": "618平台大促权重最高，辅以夏日清仓"},
]
for p in PHASES:
    p["start_date"] = START + timedelta(days=p["start_day"] - 1)
    p["end_date"] = START + timedelta(days=p["end_day"] - 1)
    p["days"] = p["end_day"] - p["start_day"] + 1
assert sum(p["budget_envelope"] for p in PHASES) == TOTAL_BUDGET_CAP

OPS_COEF = {
    "P1": {"review": (0.10, 0.13), "member": (0.52, 0.48), "repeat": (0.030, 0.050)},
    "P2": {"review": (0.13, 0.15), "member": (0.48, 0.44), "repeat": (0.060, 0.080)},
    "P3": {"review": (0.15, 0.17), "member": (0.44, 0.40), "repeat": (0.090, 0.120)},
    "P4": {"review": (0.17, 0.19), "member": (0.40, 0.36), "repeat": (0.130, 0.160)},
}

# 候选活动。cru/aovu 为相对日常基线的相对提升；UV 增量在活动期内均摊。
ACTS = [
    {"id": "C01", "name": "开业首发盛典", "layer": "main", "promo_type": "自营", "start": "2026-04-01", "end": "2026-04-07", "categories": ["纸尿裤", "奶粉"], "role": "引流+利润", "mechanism": "开业满299减60+首单礼盒+会员双倍积分", "discount": 0.20, "inc_uv": 18000, "cru": 0.18, "aovu": 0.04, "fixed": 9000, "uv_cost": 0.90, "sub": 0.06, "repeat_boost": 0.0, "member_boost": 0.0, "mandatory": True, "priority": 1},
    {"id": "C02", "name": "新客会员首单礼", "layer": "constant", "promo_type": "自营", "start": "2026-04-01", "end": "2026-04-15", "categories": ["全品类"], "role": "引流", "mechanism": "新客首单礼金+入会券包+订阅提醒", "discount": 0.08, "inc_uv": 4000, "cru": 0.08, "aovu": 0.01, "fixed": 2500, "uv_cost": 0.50, "sub": 0.07, "repeat_boost": 0.0, "member_boost": 0.08, "mandatory": True, "priority": 2},
    {"id": "C03", "name": "纸尿裤囤货引流日", "layer": "main", "promo_type": "自营", "start": "2026-04-10", "end": "2026-04-11", "categories": ["纸尿裤"], "role": "引流", "mechanism": "NB/S/M码阶梯满减+试用装回购券", "discount": 0.18, "inc_uv": 5000, "cru": 0.12, "aovu": 0.03, "fixed": 2500, "uv_cost": 0.80, "sub": 0.05, "repeat_boost": 0.0, "member_boost": 0.0, "mandatory": False, "priority": 3},
    {"id": "C04", "name": "奶粉喂养专家直播", "layer": "assist", "promo_type": "自营", "start": "2026-04-12", "end": "2026-04-13", "categories": ["奶粉"], "role": "利润", "mechanism": "营养师直播+段位奶粉组合装", "discount": 0.10, "inc_uv": 2500, "cru": 0.07, "aovu": 0.06, "fixed": 1800, "uv_cost": 0.90, "sub": 0.03, "repeat_boost": 0.0, "member_boost": 0.0, "mandatory": False, "priority": 4},
    {"id": "C05", "name": "夏季洗护体验周", "layer": "main", "promo_type": "自营", "start": "2026-04-18", "end": "2026-04-24", "categories": ["洗护"], "role": "形象", "mechanism": "洗护体验装+晒图返券+夏季护理专题", "discount": 0.18, "inc_uv": 8500, "cru": 0.10, "aovu": 0.05, "fixed": 4000, "uv_cost": 0.80, "sub": 0.05, "repeat_boost": 0.0, "member_boost": 0.0, "mandatory": False, "priority": 5},
    {"id": "C06", "name": "辅食进阶试吃营", "layer": "assist", "promo_type": "自营", "start": "2026-04-20", "end": "2026-04-21", "categories": ["辅食"], "role": "利润", "mechanism": "辅食分龄试吃+营养师内容卡片", "discount": 0.12, "inc_uv": 3000, "cru": 0.06, "aovu": 0.04, "fixed": 1500, "uv_cost": 0.80, "sub": 0.04, "repeat_boost": 0.0, "member_boost": 0.0, "mandatory": False, "priority": 6},
    {"id": "C07", "name": "五一亲子出行节", "layer": "main", "promo_type": "自营", "start": "2026-05-01", "end": "2026-05-05", "categories": ["出行装备", "玩具"], "role": "利润+形象", "mechanism": "亲子出行套装+满399减80", "discount": 0.20, "inc_uv": 14000, "cru": 0.12, "aovu": 0.07, "fixed": 6000, "uv_cost": 0.80, "sub": 0.06, "repeat_boost": 0.0, "member_boost": 0.0, "mandatory": True, "priority": 7},
    {"id": "C08", "name": "母亲节礼盒专场", "layer": "main", "promo_type": "自营", "start": "2026-05-10", "end": "2026-05-12", "categories": ["奶粉", "洗护"], "role": "利润+形象", "mechanism": "母亲节礼盒+贺卡定制+组合满减", "discount": 0.20, "inc_uv": 10000, "cru": 0.14, "aovu": 0.08, "fixed": 4500, "uv_cost": 0.90, "sub": 0.06, "repeat_boost": 0.0, "member_boost": 0.0, "mandatory": False, "priority": 8},
    {"id": "C09", "name": "会员复购积分翻倍", "layer": "constant", "promo_type": "自营", "start": "2026-05-08", "end": "2026-05-21", "categories": ["全品类"], "role": "利润", "mechanism": "会员复购积分翻倍+奶粉/纸尿裤订阅券", "discount": 0.05, "inc_uv": 5000, "cru": 0.05, "aovu": 0.02, "fixed": 2500, "uv_cost": 0.40, "sub": 0.04, "repeat_boost": 0.015, "member_boost": 0.0, "mandatory": False, "priority": 9},
    {"id": "C10", "name": "520婴童好物节", "layer": "main", "promo_type": "自营", "start": "2026-05-19", "end": "2026-05-21", "categories": ["玩具", "辅食"], "role": "形象+利润", "mechanism": "520礼赠清单+玩具辅食组合价", "discount": 0.18, "inc_uv": 9000, "cru": 0.11, "aovu": 0.06, "fixed": 3800, "uv_cost": 0.90, "sub": 0.05, "repeat_boost": 0.0, "member_boost": 0.0, "mandatory": False, "priority": 10},
    {"id": "C11", "name": "高端奶粉新品首发", "layer": "main", "promo_type": "自营", "start": "2026-05-25", "end": "2026-05-27", "categories": ["奶粉"], "role": "利润+形象", "mechanism": "高端奶粉新品首发+专家预约直播", "discount": 0.12, "inc_uv": 6500, "cru": 0.08, "aovu": 0.09, "fixed": 4200, "uv_cost": 1.00, "sub": 0.04, "repeat_boost": 0.0, "member_boost": 0.0, "mandatory": False, "priority": 11},
    {"id": "C12", "name": "六一玩具内容种草周", "layer": "assist", "promo_type": "自营", "start": "2026-05-25", "end": "2026-06-01", "categories": ["玩具"], "role": "形象", "mechanism": "达人短视频种草+六一玩具清单", "discount": 0.15, "inc_uv": 7000, "cru": 0.07, "aovu": 0.05, "fixed": 8000, "uv_cost": 1.00, "sub": 0.04, "repeat_boost": 0.0, "member_boost": 0.0, "mandatory": False, "priority": 12},
    {"id": "C13", "name": "618开门红平台大促", "layer": "main", "promo_type": "平台协同", "start": "2026-05-31", "end": "2026-06-03", "categories": ["全品类"], "role": "引流+利润", "mechanism": "平台跨店满减+店铺券+直播间加赠", "discount": 0.25, "inc_uv": 26000, "cru": 0.18, "aovu": 0.06, "fixed": 8000, "uv_cost": 0.70, "sub": 0.08, "repeat_boost": 0.0, "member_boost": 0.0, "mandatory": True, "priority": 13},
    {"id": "C14", "name": "618品类轮动期", "layer": "main", "promo_type": "平台协同", "start": "2026-06-08", "end": "2026-06-12", "categories": ["纸尿裤", "奶粉", "辅食"], "role": "引流+利润", "mechanism": "纸尿裤/奶粉/辅食三日轮动+平台资源位", "discount": 0.25, "inc_uv": 22000, "cru": 0.15, "aovu": 0.05, "fixed": 6500, "uv_cost": 0.70, "sub": 0.075, "repeat_boost": 0.0, "member_boost": 0.0, "mandatory": True, "priority": 14},
    {"id": "C15", "name": "618巅峰返场", "layer": "main", "promo_type": "平台协同", "start": "2026-06-18", "end": "2026-06-20", "categories": ["全品类"], "role": "引流", "mechanism": "618巅峰返场+平台补贴+限时券", "discount": 0.25, "inc_uv": 18000, "cru": 0.16, "aovu": 0.04, "fixed": 5500, "uv_cost": 0.75, "sub": 0.08, "repeat_boost": 0.0, "member_boost": 0.0, "mandatory": False, "priority": 15},
    {"id": "C16", "name": "夏日清仓专场", "layer": "main", "promo_type": "清仓", "start": "2026-06-24", "end": "2026-06-26", "categories": ["清仓专区"], "role": "清仓", "mechanism": "旧包装/季节尾货清仓+不叠加会员券", "discount": 0.30, "inc_uv": 8000, "cru": 0.10, "aovu": -0.03, "fixed": 3000, "uv_cost": 0.70, "sub": 0.07, "repeat_boost": 0.0, "member_boost": 0.0, "mandatory": False, "priority": 16},
    {"id": "C17", "name": "防晒洗护快闪", "layer": "main", "promo_type": "自营", "start": "2026-04-26", "end": "2026-04-28", "categories": ["洗护"], "role": "形象", "mechanism": "婴童防晒快闪+洗护加赠", "discount": 0.18, "inc_uv": 6000, "cru": 0.10, "aovu": 0.05, "fixed": 2600, "uv_cost": 1.15, "sub": 0.05, "repeat_boost": 0.0, "member_boost": 0.0, "mandatory": False, "priority": 17},
    {"id": "C18", "name": "旧包装清仓闪购", "layer": "main", "promo_type": "清仓", "start": "2026-05-15", "end": "2026-05-16", "categories": ["清仓专区"], "role": "清仓", "mechanism": "旧包装闪购+低价秒杀", "discount": 0.32, "inc_uv": 5000, "cru": 0.09, "aovu": -0.04, "fixed": 1800, "uv_cost": 0.90, "sub": 0.07, "repeat_boost": 0.0, "member_boost": 0.0, "mandatory": False, "priority": 18},
]
for a in ACTS:
    a["start_date"] = date.fromisoformat(a["start"])
    a["end_date"] = date.fromisoformat(a["end"])
    a["days"] = (a["end_date"] - a["start_date"]).days + 1

CATEGORIES = [
    {"cat": "纸尿裤", "role": "引流", "asp": 129, "margin": 0.18, "inventory": 12000, "width": 18, "depth_note": "NB/S/M核心码深度备货"},
    {"cat": "奶粉", "role": "利润", "asp": 268, "margin": 0.24, "inventory": 4500, "width": 12, "depth_note": "1/2/3段主力罐装深度备货"},
    {"cat": "辅食", "role": "利润", "asp": 79, "margin": 0.28, "inventory": 8000, "width": 16, "depth_note": "米粉/果泥/磨牙饼干分层"},
    {"cat": "洗护", "role": "形象", "asp": 69, "margin": 0.35, "inventory": 6500, "width": 14, "depth_note": "夏季洗护与防晒新品形象"},
    {"cat": "玩具", "role": "形象", "asp": 119, "margin": 0.32, "inventory": 3500, "width": 20, "depth_note": "六一内容种草宽SKU浅库存"},
    {"cat": "出行装备", "role": "利润", "asp": 399, "margin": 0.27, "inventory": 1000, "width": 8, "depth_note": "高客单窄SKU谨慎备货"},
    {"cat": "清仓专区", "role": "清仓", "asp": 59, "margin": 0.12, "inventory": 3500, "width": 10, "depth_note": "旧包装/季节尾货专区和正品隔离"},
]
PHASE_MIX = {
    "P1": {"纸尿裤": 0.38, "奶粉": 0.28, "辅食": 0.12, "洗护": 0.08, "玩具": 0.06, "出行装备": 0.06, "清仓专区": 0.02},
    "P2": {"纸尿裤": 0.34, "奶粉": 0.27, "辅食": 0.16, "洗护": 0.11, "玩具": 0.05, "出行装备": 0.05, "清仓专区": 0.02},
    "P3": {"纸尿裤": 0.30, "奶粉": 0.26, "辅食": 0.14, "洗护": 0.09, "玩具": 0.10, "出行装备": 0.08, "清仓专区": 0.03},
    "P4": {"纸尿裤": 0.31, "奶粉": 0.24, "辅食": 0.13, "洗护": 0.09, "玩具": 0.09, "出行装备": 0.07, "清仓专区": 0.07},
}
for v in PHASE_MIX.values():
    assert abs(sum(v.values()) - 1) < 1e-9

BENCH_STORES = [
    ["BB-CD-2024", "成都新店", 2680000, 0.078, 0.098, 0.322, 0.502, "2024年Q2开业"],
    ["BB-HZ-2025", "杭州新店", 2940000, 0.083, 0.104, 0.317, 0.496, "2025年Q2开业"],
    ["BB-SZ-2025", "深圳新店", 3120000, 0.079, 0.098, 0.321, 0.502, "2025年Q2开业"],
]

GATES = [
    {"gate": "G1", "day": 15, "date": "2026-04-15", "phase": "P1", "unlock": 25000, "checks": [("gmv_attain", "累计GMV达成率", 0.95), ("conversion", "累计转化率", 0.016), ("members", "累计新会员", 650), ("repeat_share", "累计复购订单占比", 0.035), ("budget_used", "累计活动预算上限", 48000)], "fail_action": "未达标则冻结P2非标投放，将20%预算转向高意向搜索与首单券"},
    {"gate": "G2", "day": 30, "date": "2026-04-30", "phase": "P2", "unlock": 75000, "checks": [("gmv_attain", "累计GMV达成率", 0.95), ("conversion", "累计转化率", 0.018), ("repeat_share", "累计复购订单占比", 0.050), ("reviews", "累计有效评价", 300), ("sellthrough", "累计售罄率", 0.10), ("budget_used", "累计活动预算上限", 73000)], "fail_action": "未达标则母亲节固定费改CPS，并提前启会员复购积分"},
    {"gate": "G3", "day": 60, "date": "2026-05-30", "phase": "P3", "unlock": 92000, "checks": [("gmv_attain", "累计GMV达成率", 0.95), ("repeat_share", "累计复购订单占比", 0.085), ("uv_cost", "增量UV成本上限", 0.85), ("sellthrough", "累计售罄率", 0.30), ("budget_used", "累计活动预算上限", 148000)], "fail_action": "未达标则削减泛流量，仅保留纸尿裤/奶粉高ROI资源位"},
    {"gate": "G4", "day": 90, "date": "2026-06-29", "phase": "P4", "unlock": 0, "checks": [("gmv_attain", "累计GMV达成率", 1.00), ("roi", "活动ROI", 4.00), ("repeat_share", "累计复购订单占比", 0.110), ("reviews", "累计有效评价", 2400), ("sellthrough", "累计售罄率", 0.65), ("budget_used", "累计活动预算上限", 240000)], "fail_action": "未达标则进入14天修复期，延后常规运营授权"},
]

def interp(a, b, n, den):
    return a + (b - a) * n / den

def money(x):
    return round(x, 2)

def pair_text(pair):
    return f"{pair[0]*100:.1f}%→{pair[1]*100:.1f}%"

def fmt_metric_value(key, value):
    if key in ("gmv_attain", "conversion", "repeat_share", "sellthrough"):
        return f"{value*100:.2f}%"
    if key == "budget_used":
        return f"{value:,.2f}元"
    if key == "uv_cost":
        return f"{value:.3f}元/UV"
    if key == "roi":
        return f"{value:.2f}"
    return f"{value:,.0f}"

def fmt_metric_threshold(key, value):
    return fmt_metric_value(key, value)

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

# 一、90天日常基线。
DAILY = []
for p in PHASES:
    den = p["end_day"] - p["start_day"]
    for day in range(p["start_day"], p["end_day"] + 1):
        n = day - p["start_day"]
        dt = START + timedelta(days=day - 1)
        uv = round(interp(p["uv0"], p["uv1"], n, den) * WEEKDAY_INDEX[dt.weekday()], 2)
        cr = round(interp(p["cr0"], p["cr1"], n, den), 6)
        aov = round(interp(p["aov0"], p["aov1"], n, den), 2)
        review = round(interp(*OPS_COEF[p["phase"]]["review"], n, den), 6)
        member = round(interp(*OPS_COEF[p["phase"]]["member"], n, den), 6)
        repeat = round(interp(*OPS_COEF[p["phase"]]["repeat"], n, den), 6)
        row = {"day": day, "date": dt, "phase": p["phase"], "weekday": "周" + WEEKDAY_CN[dt.weekday()], "base_uv": uv, "base_cr": cr, "base_aov": aov, "review_rate": review, "member_rate": member, "repeat_rate": repeat}
        row["base_gmv"] = row["base_uv"] * row["base_cr"] * row["base_aov"]
        DAILY.append(row)
assert len(DAILY) == 90 and DAILY[-1]["date"] == END

# 二、目标拆解：无本店同比基数，用3家基准新店爬坡曲线均值×季节/大促节点指数归一化。
bench_weight = {p["phase"]: sum(s[3 + i] for s in BENCH_STORES) / len(BENCH_STORES) for i, p in enumerate(PHASES)}
for p in PHASES:
    assert abs(bench_weight[p["phase"]] - p["cohort_weight"]) < 1e-9
    p["raw_weight"] = p["cohort_weight"] * p["season_index"]
raw_total = sum(p["raw_weight"] for p in PHASES)
for p in PHASES:
    p["norm_weight"] = p["raw_weight"] / raw_total
    p["target_gmv"] = TOTAL_TARGET_GMV * p["norm_weight"]
    p["target_uv"] = p["target_gmv"] / (p["bench_cr"] * p["bench_aov"])
    p["target_daily_uv"] = p["target_uv"] / p["days"]
assert abs(sum(p["target_gmv"] for p in PHASES) - TOTAL_TARGET_GMV) < 0.01

# 三、候选活动独立测算。预算=固定制作/资源费+增量UV×边际UV成本+独立增量GMV×补贴率。
for a in ACTS:
    uv_day = a["inc_uv"] / a["days"]
    base = total = 0.0
    for r in DAILY:
        if a["start_date"] <= r["date"] <= a["end_date"]:
            b = r["base_uv"] * r["base_cr"] * r["base_aov"]
            n = (r["base_uv"] + uv_day) * r["base_cr"] * (1 + a["cru"]) * r["base_aov"] * (1 + a["aovu"])
            base += b
            total += n
    a["base_window_gmv"] = base
    a["expected_window_gmv"] = total
    a["inc_gmv"] = total - base
    a["traffic_cost"] = a["inc_uv"] * a["uv_cost"]
    a["subsidy_cost"] = a["inc_gmv"] * a["sub"]
    a["budget"] = a["fixed"] + a["traffic_cost"] + a["subsidy_cost"]
    a["roi"] = a["inc_gmv"] / a["budget"]
    a["uv_per_day"] = uv_day

def compliance_issues(a):
    out = []
    if a["promo_type"] == "清仓":
        if a["discount"] > 0.30:
            out.append("清仓折扣超过30%硬上限")
        if a["start_date"] < PHASES[3]["start_date"]:
            out.append("清仓专场不得早于D61")
    elif a["promo_type"] == "平台协同":
        if not (PLATFORM_618_START <= a["start_date"] and a["end_date"] <= PLATFORM_618_END):
            out.append("平台协同25%档仅限618窗口")
        if a["discount"] > 0.25:
            out.append("平台协同折扣超过25%")
    elif a["layer"] == "constant" and a["discount"] > 0.10:
        out.append("常设会员/首单机制券效不得超过10%")
    elif a["layer"] != "constant" and a["discount"] > 0.20:
        out.append("非大促自营主/辅活动折扣不得超过20%")
    return out

def overlap_days(a, b):
    return max(0, (min(a["end_date"], b["end_date"]) - max(a["start_date"], b["start_date"])).days + 1)

def full_gap_days(a, b):
    if overlap_days(a, b):
        return 0
    if a["end_date"] < b["start_date"]:
        return (b["start_date"] - a["end_date"]).days - 1
    return (a["start_date"] - b["end_date"]).days - 1

def conflict_reasons(a, selected):
    reasons = []
    if a["layer"] == "constant":
        return reasons
    for b in selected:
        if b["layer"] == "constant":
            continue
        od = overlap_days(a, b)
        pair_main = a["layer"] == "main" and b["layer"] == "main"
        if pair_main:
            if od:
                reasons.append(f"与{b['id']}主活动重叠{od}天")
            elif full_gap_days(a, b) < 2:
                reasons.append(f"与{b['id']}主活动间隔仅{full_gap_days(a,b)}个完整自然日(<2)")
        elif od:
            same_cat = bool(set(a["categories"]) & set(b["categories"]) or "全品类" in a["categories"] or "全品类" in b["categories"])
            if od > 2:
                reasons.append(f"辅/主活动与{b['id']}重叠{od}天(>2)")
            if same_cat:
                reasons.append(f"辅/主活动与{b['id']}品类相交")
    return reasons

# 四、按规则筛选：合规前置→必排锚点→逐阶段ROI贪心→冲突校验→阶段预算信封。
for a in ACTS:
    issues = compliance_issues(a)
    a["compliance"] = "通过" if not issues else "不通过"
    a["compliance_note"] = "；".join(issues)
selected = sorted([a for a in ACTS if a["mandatory"] and not compliance_issues(a)], key=lambda x: x["start_date"])
phase_used = {p["phase"]: 0.0 for p in PHASES}
phase_of_date = lambda dt: next(p["phase"] for p in PHASES if p["start_date"] <= dt <= p["end_date"])
for a in selected:
    a["decision"] = "入选"
    a["decision_reason"] = "阶段锚点/平台大促或冷启动基础设施，预算优先保障"
    a["budget_phase"] = phase_of_date(a["start_date"])
    phase_used[a["budget_phase"]] += a["budget"]
rejected = []
for p in PHASES:
    opts = [a for a in ACTS if not a["mandatory"] and a["compliance"] == "通过" and phase_of_date(a["start_date"]) == p["phase"]]
    for a in sorted(opts, key=lambda x: (-x["roi"], x["priority"])):
        conflicts = conflict_reasons(a, selected)
        if conflicts:
            a["decision"] = "未入选"
            a["decision_reason"] = "冲突淘汰：" + "；".join(conflicts)
            rejected.append(a)
            continue
        if phase_used[p["phase"]] + a["budget"] > p["budget_envelope"]:
            a["decision"] = "未入选"
            a["decision_reason"] = f"预算淘汰：{p['phase']}阶段信封剩余不足，本轮跳过且不复活"
            rejected.append(a)
            continue
        a["decision"] = "入选"
        a["decision_reason"] = "合规、无冲突且在阶段预算信封内；按独立ROI降序入选"
        a["budget_phase"] = p["phase"]
        selected.append(a)
        phase_used[p["phase"]] += a["budget"]
for a in [x for x in ACTS if x["compliance"] == "不通过"]:
    a["decision"] = "未入选"
    a["decision_reason"] = "合规淘汰：" + a["compliance_note"]
    rejected.append(a)
selected = sorted(selected, key=lambda x: (x["start_date"], x["priority"]))
expected_selected = {"C01", "C02", "C03", "C04", "C05", "C06", "C07", "C08", "C09", "C10", "C11", "C13", "C14", "C16"}
assert {a["id"] for a in selected} == expected_selected
assert {a["id"]: a["decision"] for a in ACTS}["C12"] == "未入选"
assert {a["id"]: a["decision"] for a in ACTS}["C15"] == "未入选"
assert {a["id"]: a["decision"] for a in ACTS}["C17"] == "未入选"
assert {a["id"]: a["decision"] for a in ACTS}["C18"] == "未入选"

# 五、把入选活动叠加到日常基线。UV增量相加；转化/客单提升线性相加并分别封顶30%/20%。
for r in DAILY:
    acts = [a for a in selected if a["start_date"] <= r["date"] <= a["end_date"]]
    r["active_ids"] = "、".join(a["id"] for a in acts) or "-"
    r["active_names"] = "；".join(a["name"] for a in acts) or "日常经营"
    r["inc_uv"] = sum(a["inc_uv"] / a["days"] for a in acts)
    r["cr_up"] = min(sum(a["cru"] for a in acts), 0.30)
    r["aov_up"] = min(sum(a["aovu"] for a in acts), 0.20)
    r["plan_uv"] = r["base_uv"] + r["inc_uv"]
    r["plan_cr"] = r["base_cr"] * (1 + r["cr_up"])
    r["plan_aov"] = r["base_aov"] * (1 + r["aov_up"])
    r["plan_gmv"] = r["plan_uv"] * r["plan_cr"] * r["plan_aov"]
    r["inc_gmv"] = r["plan_gmv"] - r["base_gmv"]
    r["orders"] = r["plan_uv"] * r["plan_cr"]
    r["member_rate_final"] = r["member_rate"] + sum(a["member_boost"] for a in acts)
    r["repeat_rate_final"] = r["repeat_rate"] + sum(a["repeat_boost"] for a in acts)
    r["members"] = r["orders"] * r["member_rate_final"]
    r["repeat_orders"] = r["orders"] * r["repeat_rate_final"]
    r["reviews"] = r["orders"] * r["review_rate"]

# 六、阶段汇总、品类贡献、预算与门禁指标。
def sum_rows(rows, key):
    return sum(r[key] for r in rows)

for p in PHASES:
    rows = [r for r in DAILY if r["phase"] == p["phase"]]
    p["base_gmv"] = sum_rows(rows, "base_gmv")
    p["plan_gmv"] = sum_rows(rows, "plan_gmv")
    p["inc_gmv"] = sum_rows(rows, "inc_gmv")
    p["plan_uv"] = sum_rows(rows, "plan_uv")
    p["orders"] = sum_rows(rows, "orders")
    p["members"] = sum_rows(rows, "members")
    p["repeat_orders"] = sum_rows(rows, "repeat_orders")
    p["reviews"] = sum_rows(rows, "reviews")
    p["cr"] = p["orders"] / p["plan_uv"]
    p["aov"] = p["plan_gmv"] / p["orders"]
    p["attain"] = p["plan_gmv"] / p["target_gmv"]
    p["budget_used"] = sum(a["budget"] for a in selected if a["budget_phase"] == p["phase"])

TOTALS = {
    "base_gmv": sum(p["base_gmv"] for p in PHASES),
    "plan_gmv": sum(p["plan_gmv"] for p in PHASES),
    "inc_gmv": sum(p["inc_gmv"] for p in PHASES),
    "plan_uv": sum(p["plan_uv"] for p in PHASES),
    "orders": sum(p["orders"] for p in PHASES),
    "members": sum(p["members"] for p in PHASES),
    "repeat_orders": sum(p["repeat_orders"] for p in PHASES),
    "reviews": sum(p["reviews"] for p in PHASES),
    "budget": sum(a["budget"] for a in selected),
    "traffic_cost": sum(a["traffic_cost"] for a in selected),
    "fixed_cost": sum(a["fixed"] for a in selected),
    "subsidy_cost": sum(a["subsidy_cost"] for a in selected),
    "inc_uv": sum(a["inc_uv"] for a in selected),
    "standalone_inc_gmv": sum(a["inc_gmv"] for a in selected),
}
TOTALS["cr"] = TOTALS["orders"] / TOTALS["plan_uv"]
TOTALS["aov"] = TOTALS["plan_gmv"] / TOTALS["orders"]
TOTALS["attain"] = TOTALS["plan_gmv"] / TOTAL_TARGET_GMV
TOTALS["roi"] = TOTALS["inc_gmv"] / TOTALS["budget"]
TOTALS["standalone_roi"] = TOTALS["standalone_inc_gmv"] / TOTALS["budget"]
TOTALS["uv_cost"] = TOTALS["traffic_cost"] / TOTALS["inc_uv"]
assert abs(TOTALS["budget"] - (TOTALS["traffic_cost"] + TOTALS["fixed_cost"] + TOTALS["subsidy_cost"])) < 0.01

cat_rows = []
total_inventory_units = sum(c["inventory"] for c in CATEGORIES)
total_units_sold = 0.0
for c in CATEGORIES:
    gmv = sum(p["plan_gmv"] * PHASE_MIX[p["phase"]][c["cat"]] for p in PHASES)
    units = gmv / c["asp"]
    total_units_sold += units
    cat_rows.append({**c, "gmv": gmv, "share": gmv / TOTALS["plan_gmv"], "units": units, "sellthrough": units / c["inventory"], "margin_amt": gmv * c["margin"]})
TOTALS["units_sold"] = total_units_sold
TOTALS["inventory_units"] = total_inventory_units
TOTALS["sellthrough"] = total_units_sold / total_inventory_units
TOTALS["margin_amt"] = sum(c["margin_amt"] for c in cat_rows)
TOTALS["margin_rate"] = TOTALS["margin_amt"] / TOTALS["plan_gmv"]

phase_cum_sell = {}
cum_units = 0.0
for p in PHASES:
    units = sum(p["plan_gmv"] * PHASE_MIX[p["phase"]][c["cat"]] / c["asp"] for c in CATEGORIES)
    cum_units += units
    phase_cum_sell[p["phase"]] = cum_units / total_inventory_units

cum = {"gmv": 0, "target": 0, "uv": 0, "orders": 0, "members": 0, "repeat": 0, "reviews": 0, "budget": 0, "traffic": 0, "incuv": 0}
gate_rows = []
for p in PHASES:
    rows = [r for r in DAILY if r["phase"] == p["phase"]]
    cum["gmv"] += p["plan_gmv"]
    cum["target"] += p["target_gmv"]
    cum["uv"] += p["plan_uv"]
    cum["orders"] += p["orders"]
    cum["members"] += p["members"]
    cum["repeat"] += p["repeat_orders"]
    cum["reviews"] += p["reviews"]
    cum["budget"] += p["budget_used"]
    acts_ph = [a for a in selected if a["budget_phase"] == p["phase"]]
    cum["traffic"] += sum(a["traffic_cost"] for a in acts_ph)
    cum["incuv"] += sum(a["inc_uv"] for a in acts_ph)
    g = next(x for x in GATES if x["phase"] == p["phase"])
    vals = {"gmv_attain": cum["gmv"] / cum["target"], "conversion": cum["orders"] / cum["uv"], "members": cum["members"], "repeat_share": cum["repeat"] / cum["orders"], "reviews": cum["reviews"], "sellthrough": phase_cum_sell[p["phase"]], "budget_used": cum["budget"], "uv_cost": cum["traffic"] / cum["incuv"], "roi": TOTALS["roi"]}
    checks = []
    ok = True
    for key, label, th in g["checks"]:
        if key in ("budget_used", "uv_cost"):
            passed = vals[key] <= th
            comp = "≤"
        else:
            passed = vals[key] >= th
            comp = "≥"
        ok = ok and passed
        checks.append({"key": key, "label": label, "threshold": th, "value": vals[key], "cmp": comp, "pass": passed})
    gate_rows.append({**g, "values": vals, "check_rows": checks, "status": "预计达标" if ok else "预计未达标"})

# 七、附件01。
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "阶段目标拆解"
rows = []
for p in PHASES:
    rows.append([p["phase"], p["name"], f"D{p['start_day']}-D{p['end_day']}", str(p["start_date"]), str(p["end_date"]), p["days"], p["cohort_weight"], p["season_index"], p["raw_weight"], p["norm_weight"], money(p["target_gmv"]), p["bench_cr"], p["bench_aov"], money(p["target_uv"]), money(p["target_daily_uv"]), p["season_note"]])
rows.append(["合计", "-", "D1-D90", str(START), str(END), 90, 1.0, "-", round(raw_total, 4), 1.0, money(TOTAL_TARGET_GMV), "-", "-", money(sum(p["target_uv"] for p in PHASES)), money(sum(p["target_uv"] for p in PHASES) / 90), "目标=基准曲线权重×季节/大促节点指数后归一化"])
write_sheet(ws, "棉朵BloomBaby天猫新店90天GMV目标拆解", ["阶段", "阶段名", "日序", "开始", "结束", "天数", "基准曲线权重", "季节/大促节点指数", "未归一权重", "归一权重", "目标GMV", "基准CR", "基准AOV", "目标UV", "日均目标UV", "依据"], rows, [8, 14, 12, 12, 12, 8, 14, 14, 12, 12, 14, 10, 10, 12, 12, 48], notes=["新店无本店同比基数；以3家同业态Q2开业门店作为同比替代基准，再乘季节/大促节点指数。"])
ws = wb.create_sheet("日常基线参数")
rows = [[p["phase"], p["uv0"], p["uv1"], p["cr0"], p["cr1"], p["aov0"], p["aov1"], pair_text(OPS_COEF[p["phase"]]["review"]), pair_text(OPS_COEF[p["phase"]]["member"]), pair_text(OPS_COEF[p["phase"]]["repeat"])] for p in PHASES]
write_sheet(ws, "日常基线插值参数", ["阶段", "起始UV", "期末UV", "起始CR", "期末CR", "起始AOV", "期末AOV", "评价率(起,止)", "会员率(起,止)", "复购订单占比(起,止)"], rows, [8, 10, 10, 10, 10, 10, 10, 18, 18, 20])
ws = wb.create_sheet("星期指数")
write_sheet(ws, "星期流量指数", ["星期", "指数"], [["周一", 0.96], ["周二", 0.98], ["周三", 1.00], ["周四", 1.02], ["周五", 1.05], ["周六", 1.08], ["周日", 1.04]], [10, 10])
ws = wb.create_sheet("90天日常基线")
rows = [[r["day"], str(r["date"]), r["weekday"], r["phase"], r["base_uv"], r["base_cr"], r["base_aov"], money(r["base_gmv"]), r["review_rate"], r["member_rate"], r["repeat_rate"]] for r in DAILY]
write_sheet(ws, "90天日常经营基线（未叠加活动）", ["D日", "日期", "星期", "阶段", "基线UV", "基线CR", "基线AOV", "基线GMV", "评价率", "会员率", "复购订单占比"], rows, [8, 12, 8, 8, 12, 10, 10, 14, 10, 10, 14])
wb.save(os.path.join(ATT, "附件01_90天阶段目标与日常基线.xlsx"))

# 八、附件02。
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "候选活动全量"
headers = ["活动ID", "活动名称", "层级", "类型", "开始", "结束", "天数", "类目", "品类角色", "机制", "折扣", "增量UV", "CR提升", "AOV提升", "固定费", "UV成本", "补贴率", "复购pp", "会员pp", "必排", "优先级"]
rows = [[a["id"], a["name"], a["layer"], a["promo_type"], a["start"], a["end"], a["days"], "、".join(a["categories"]), a["role"], a["mechanism"], a["discount"], a["inc_uv"], a["cru"], a["aovu"], a["fixed"], a["uv_cost"], a["sub"], a["repeat_boost"], a["member_boost"], "是" if a["mandatory"] else "否", a["priority"]] for a in ACTS]
write_sheet(ws, "冷启动活动候选库（18个）", headers, rows, [10, 22, 10, 10, 12, 12, 8, 22, 14, 44, 8, 10, 10, 10, 10, 10, 10, 10, 10, 8, 8])
ws = wb.create_sheet("参数口径")
write_sheet(ws, "候选库参数口径", ["字段", "口径"], [
    ["增量UV", "活动期总增量UV，测算时按活动天数均摊；计划值可为小数"],
    ["CR/AOV提升", "相对当日日常基线的相对提升；叠加时线性相加，CR提升封顶30%、AOV提升封顶20%"],
    ["预算", "固定费+增量UV×边际UV成本+独立增量GMV×补贴率"],
    ["独立增量GMV", "假设该活动单独运行时的活动期GMV-日常基线GMV；用于候选筛选ROI"],
    ["日历增量GMV", "全部入选活动叠加后日历GMV-日常基线GMV；用于最终ROI和门禁"],
], [18, 92])
wb.save(os.path.join(ATT, "附件02_冷启动活动候选库.xlsx"))

# 九、附件03。
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "品类角色矩阵"
rows = [[c["cat"], c["role"], c["width"], c["asp"], c["margin"], c["inventory"], c["depth_note"]] for c in CATEGORIES]
write_sheet(ws, "棉朵BloomBaby新店品类角色矩阵", ["品类", "角色", "SKU宽度", "均价ASP", "毛利率", "开业库存件数", "宽度/深度策略"], rows, [14, 10, 10, 10, 10, 14, 44])
ws = wb.create_sheet("阶段品类贡献")
rows = []
for ph, mix in PHASE_MIX.items():
    rows.append([ph] + [mix[c["cat"]] for c in CATEGORIES] + [sum(mix.values())])
write_sheet(ws, "阶段品类GMV贡献结构（每阶段合计100%）", ["阶段"] + [c["cat"] for c in CATEGORIES] + ["合计"], rows, [8] + [12] * len(CATEGORIES) + [10])
ws = wb.create_sheet("库存安全线")
rows = [[c["cat"], c["inventory"], round(c["inventory"] * 0.25), "低于25%库存深度触发补货/停投", "清仓专区不补货"] for c in CATEGORIES]
write_sheet(ws, "开业库存与补货安全线", ["品类", "开业库存件数", "安全线25%件数", "补货规则", "例外"], rows, [14, 14, 14, 42, 24])
wb.save(os.path.join(ATT, "附件03_品类角色库存与贡献结构.xlsx"))

# 十、附件04。
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "排期规则"
write_sheet(ws, "新店冷启动排期与筛选规则R-01~R-08", ["规则", "内容", "目的"], [
    ["R-01", "日历周期固定为2026-04-01~2026-06-29（D1~D90），分P1冷启动验证/P2转化修复/P3放量爬坡/P4大促冲刺四阶段", "保证冷启动节奏先于单场大促"],
    ["R-02", "C01开业首发盛典、C02新客会员首单礼、C07五一亲子出行节、C13 618开门红、C14 618品类轮动为必排锚点，预算优先保障", "锁定冷启动关键骨架"],
    ["R-03", "两个主活动不得重叠，且相邻间隔至少2个完整自然日；辅活动与主活动可跨品类重叠最多2天，品类相交则禁止；常设机制不参与冲突", "防止流量与价格互相污染"],
    ["R-04", "自营主/辅活动折扣≤20%；常设机制≤10%；平台协同25%档仅限2026-05-31~06-20；清仓≤30%且不得早于D61", "价格合规"],
    ["R-05", "候选独立增量GMV=活动期[（基线UV+均摊增量UV）×基线CR×(1+CR提升)×基线AOV×(1+AOV提升)-基线GMV]逐日求和", "统一GMV测算"],
    ["R-06", "预算=固定费+增量UV×边际UV成本+独立增量GMV×补贴率；独立ROI=独立增量GMV÷预算", "预算倒推闭环"],
    ["R-07", "总预算上限240,000元；P1/P2/P3/P4阶段信封分别为48,000/25,000/75,000/92,000元；可选候选在各自启动阶段内按独立ROI降序贪心，超信封跳过且不复活", "门禁解锁和预算约束"],
    ["R-08", "最终日历中UV增量相加、CR提升线性相加封顶30%、AOV提升线性相加封顶20%；日历ROI=叠加后增量GMV÷入选预算", "保证最终GMV=UV×CR×AOV可逐环勾稽"],
], [10, 92, 36])
ws = wb.create_sheet("预算门禁")
rows = [[p["phase"], p["name"], p["budget_envelope"], "按活动开始日归属阶段", "累计上限" + str(sum(x["budget_envelope"] for x in PHASES[:i + 1]))] for i, p in enumerate(PHASES)]
rows.append(["合计", "90天", TOTAL_BUDGET_CAP, "阶段信封合计=总预算", TOTAL_BUDGET_CAP])
write_sheet(ws, "活动预算信封", ["阶段", "阶段名", "阶段信封", "归属口径", "累计上限"], rows, [8, 14, 14, 28, 14])
ws = wb.create_sheet("里程碑门禁")
rows = []
for g in GATES:
    rows.append([g["gate"], g["date"], f"D{g['day']}", g["phase"], "；".join(f"{lab}{'≤' if key in ('budget_used','uv_cost') else '≥'}{fmt_metric_threshold(key, th)}" for key, lab, th in g["checks"]), g["unlock"], g["fail_action"]])
write_sheet(ws, "阶段里程碑判定门禁", ["门禁", "日期", "日序", "阶段", "通过条件", "解锁下一阶段预算", "未通过动作"], rows, [8, 12, 8, 8, 80, 18, 58])
wb.save(os.path.join(ATT, "附件04_排期规则预算与里程碑门禁.xlsx"))

# 十一、附件05。
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "基准门店曲线"
rows = BENCH_STORES + [["平均", "3店均值", round(sum(s[2] for s in BENCH_STORES) / 3), bench_weight["P1"], bench_weight["P2"], bench_weight["P3"], bench_weight["P4"], "作为新店同比替代基数"]]
write_sheet(ws, "同业态新店90天爬坡基准", ["门店ID", "门店", "90天GMV", "P1占比", "P2占比", "P3占比", "P4占比", "备注"], rows, [14, 12, 14, 10, 10, 10, 10, 34], notes=["本店为新店，无本店同比基数；本条曲线是目标拆解的同比替代依据。"])
ws = wb.create_sheet("季节大促节点指数")
rows = [[p["phase"], p["season_index"], p["season_note"]] for p in PHASES]
write_sheet(ws, "季节/大促节点修正指数", ["阶段", "指数", "依据"], rows, [8, 10, 76])
ws = wb.create_sheet("经营基准")
rows = [[p["phase"], p["bench_cr"], p["bench_aov"], pair_text(OPS_COEF[p["phase"]]["review"]), pair_text(OPS_COEF[p["phase"]]["member"]), pair_text(OPS_COEF[p["phase"]]["repeat"])] for p in PHASES]
write_sheet(ws, "转化/客单/运营指标基准", ["阶段", "基准CR", "基准AOV", "评价率(起,止)", "会员率(起,止)", "复购订单占比(起,止)"], rows, [8, 10, 10, 18, 18, 20])
ws = wb.create_sheet("流量成本基准")
write_sheet(ws, "新店冷启动流量成本基准", ["流量类型", "边际UV成本参考", "使用口径"], [["平台大促资源位", "0.70-0.80元/UV", "C13~C16使用"], ["搜索/推荐付费流量", "0.80-1.20元/UV", "多数自营主活动使用"], ["私域/会员触达", "0.40-0.60元/UV", "C02/C09常设机制使用"], ["内容种草", "约1.00元/UV且固定制作费高", "C12使用"]], [22, 24, 46])
wb.save(os.path.join(ATT, "附件05_冷启动基准与季节指数.xlsx"))

# 十二、交付物。
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "结论摘要"
write_sheet(ws, "棉朵BloomBaby新店开业90天爬坡活动日历——结论摘要", ["项目", "结果", "口径/依据"], [
    ["日历周期", f"{START}~{END}（D1~D90）", "R-01"],
    ["90天目标GMV", money(TOTAL_TARGET_GMV), "基准门店曲线×季节/大促节点指数归一化"],
    ["计划GMV", money(TOTALS["plan_gmv"]), "90天逐日UV×CR×AOV求和"],
    ["目标达成率", f"{TOTALS['attain']*100:.2f}%", "计划GMV÷目标GMV"],
    ["日常基线GMV", money(TOTALS["base_gmv"]), "附件01逐日基线"],
    ["活动增量GMV", money(TOTALS["inc_gmv"]), "叠加后日历GMV-基线GMV"],
    ["入选/未入选", f"{len(selected)}个/{len(ACTS)-len(selected)}个", "C12/C17冲突、C15预算、C18合规"],
    ["活动预算", money(TOTALS["budget"]), f"固定{TOTALS['fixed_cost']:.2f}+流量{TOTALS['traffic_cost']:.2f}+补贴{TOTALS['subsidy_cost']:.2f}"],
    ["活动ROI", round(TOTALS["roi"], 2), "叠加增量GMV÷入选预算"],
    ["增量UV成本", round(TOTALS["uv_cost"], 3), "流量成本÷增量UV"],
    ["计划UV/订单/CR/AOV", f"{TOTALS['plan_uv']:.0f}/{TOTALS['orders']:.0f}/{TOTALS['cr']*100:.2f}%/{TOTALS['aov']:.2f}", "GMV分解链"],
    ["售罄率", f"{TOTALS['sellthrough']*100:.2f}%", "品类销量÷开业库存"],
], [20, 58, 50])
ws = wb.create_sheet("90天排期总表")
rows = [[r["day"], str(r["date"]), r["phase"], r["active_ids"], r["active_names"], money(r["base_uv"]), money(r["inc_uv"]), money(r["plan_uv"]), round(r["plan_cr"], 6), money(r["plan_aov"]), money(r["plan_gmv"]), money(r["inc_gmv"])] for r in DAILY]
write_sheet(ws, "90天逐日排期与GMV分解", ["D日", "日期", "阶段", "活动ID", "活动", "基线UV", "增量UV", "计划UV", "计划CR", "计划AOV", "计划GMV", "增量GMV"], rows, [8, 12, 8, 18, 42, 10, 10, 10, 10, 10, 12, 12])
ws = wb.create_sheet("活动日历")
rows = []
for a in selected:
    rows.append([a["id"], a["name"], a["start"], a["end"], a["days"], a["budget_phase"], a["layer"], "、".join(a["categories"]), a["mechanism"], money(a["inc_gmv"]), money(a["budget"]), round(a["roi"], 2), a["decision_reason"]])
write_sheet(ws, "入选活动排期总表（14个）", ["活动ID", "名称", "开始", "结束", "天数", "预算阶段", "层级", "类目", "机制", "独立增量GMV", "预算", "独立ROI", "入选依据"], rows, [9, 22, 12, 12, 8, 10, 10, 22, 48, 14, 12, 10, 44])
ws = wb.create_sheet("候选测算取舍")
rows = []
for a in sorted(ACTS, key=lambda x: x["priority"]):
    rows.append([a["id"], a["name"], "是" if a["mandatory"] else "否", a["compliance"], money(a["base_window_gmv"]), money(a["expected_window_gmv"]), money(a["inc_gmv"]), money(a["traffic_cost"]), money(a["subsidy_cost"]), money(a["budget"]), round(a["roi"], 2), a["decision"], a["decision_reason"]])
write_sheet(ws, "全部候选GMV预算测算与取舍（18个）", ["活动ID", "名称", "必排", "合规", "窗口基线GMV", "窗口预期GMV", "独立增量GMV", "流量成本", "补贴成本", "预算", "独立ROI", "结论", "原因"], rows, [9, 22, 8, 8, 14, 14, 14, 12, 12, 12, 10, 10, 58])
ws = wb.create_sheet("阶段目标勾稽")
rows = []
for p in PHASES:
    rows.append([p["phase"], money(p["target_gmv"]), money(p["base_gmv"]), money(p["inc_gmv"]), money(p["plan_gmv"]), f"{p['attain']*100:.2f}%", money(p["plan_uv"]), money(p["orders"]), f"{p['cr']*100:.2f}%", money(p["aov"]), money(p["budget_used"]), money(p["budget_envelope"])])
rows.append(["合计", money(TOTAL_TARGET_GMV), money(TOTALS["base_gmv"]), money(TOTALS["inc_gmv"]), money(TOTALS["plan_gmv"]), f"{TOTALS['attain']*100:.2f}%", money(TOTALS["plan_uv"]), money(TOTALS["orders"]), f"{TOTALS['cr']*100:.2f}%", money(TOTALS["aov"]), money(TOTALS["budget"]), money(TOTAL_BUDGET_CAP)])
write_sheet(ws, "阶段目标-基线-活动增量勾稽", ["阶段", "目标GMV", "基线GMV", "活动增量", "计划GMV", "达成率", "计划UV", "订单", "CR", "AOV", "预算使用", "预算信封"], rows, [8, 14, 14, 14, 14, 10, 12, 10, 10, 10, 12, 12])
ws = wb.create_sheet("里程碑门禁")
rows = []
for g in gate_rows:
    detail = "；".join(f"{c['label']}{c['cmp']}{fmt_metric_threshold(c['key'], c['threshold'])}，预测{fmt_metric_value(c['key'], c['value'])}{'✓' if c['pass'] else '×'}" for c in g["check_rows"])
    rows.append([g["gate"], g["date"], g["phase"], detail, g["status"], g["unlock"], g["fail_action"]])
write_sheet(ws, "阶段里程碑门禁预测判定", ["门禁", "日期", "阶段", "逐项判定", "计划口径结论", "解锁预算", "未通过动作"], rows, [8, 12, 8, 100, 14, 12, 58])
ws = wb.create_sheet("品类角色贡献")
rows = []
for c in cat_rows:
    rows.append([c["cat"], c["role"], money(c["gmv"]), f"{c['share']*100:.2f}%", c["asp"], money(c["units"]), c["inventory"], f"{c['sellthrough']*100:.2f}%", money(c["margin_amt"]), c["depth_note"]])
rows.append(["合计", "-", money(TOTALS["plan_gmv"]), "100.00%", "-", money(TOTALS["units_sold"]), TOTALS["inventory_units"], f"{TOTALS['sellthrough']*100:.2f}%", money(TOTALS["margin_amt"]), f"毛利率{TOTALS['margin_rate']*100:.2f}%"])
write_sheet(ws, "品类角色贡献与售罄勾稽", ["品类", "角色", "计划GMV", "贡献占比", "ASP", "销量", "库存", "售罄率", "毛利额", "备注"], rows, [14, 10, 14, 10, 10, 12, 12, 10, 12, 44])
ws = wb.create_sheet("复算索引")
write_sheet(ws, "关键数字复算索引", ["数字", "公式/来源", "结果"], [
    ["目标GMV", "3,200,000×各阶段归一权重；权重=基准曲线均值×季节/大促节点指数", money(TOTAL_TARGET_GMV)],
    ["计划GMV", "Σ逐日(基线UV+活动增量UV)×基线CR×(1+CR提升)×基线AOV×(1+AOV提升)", money(TOTALS["plan_gmv"])],
    ["活动增量GMV", f"{TOTALS['plan_gmv']:.2f}-{TOTALS['base_gmv']:.2f}", money(TOTALS["inc_gmv"])],
    ["预算", f"固定{TOTALS['fixed_cost']:.2f}+流量{TOTALS['traffic_cost']:.2f}+补贴{TOTALS['subsidy_cost']:.2f}", money(TOTALS["budget"])],
    ["ROI", f"{TOTALS['inc_gmv']:.2f}/{TOTALS['budget']:.2f}", round(TOTALS["roi"], 4)],
    ["增量UV成本", f"{TOTALS['traffic_cost']:.2f}/{TOTALS['inc_uv']}", round(TOTALS["uv_cost"], 4)],
    ["CR", f"订单{TOTALS['orders']:.2f}/UV{TOTALS['plan_uv']:.2f}", f"{TOTALS['cr']*100:.4f}%"],
    ["AOV", f"GMV{TOTALS['plan_gmv']:.2f}/订单{TOTALS['orders']:.2f}", money(TOTALS["aov"])],
    ["售罄率", f"销量{TOTALS['units_sold']:.2f}/库存{TOTALS['inventory_units']}", f"{TOTALS['sellthrough']*100:.4f}%"],
], [20, 90, 18])
wb.save(os.path.join(DEL, "棉朵BloomBaby新店开业90天爬坡活动日历.xlsx"))

# 十三、stats.json。
stats = {
    "tid": TID,
    "scene": "棉朵BloomBaby天猫新店2026-04-01开业90天爬坡：冷启动节奏+里程碑门禁",
    "period": {"start": str(START), "end": str(END), "days": 90},
    "target": {
        "total_gmv": TOTAL_TARGET_GMV,
        "method": "无本店同比基数；3家同业态新店曲线均值×季节/大促节点指数归一化",
        "raw_weight_total": raw_total,
        "phase": {p["phase"]: {"name": p["name"], "norm_weight": p["norm_weight"], "target_gmv": p["target_gmv"], "target_uv": p["target_uv"], "bench_cr": p["bench_cr"], "bench_aov": p["bench_aov"]} for p in PHASES},
    },
    "selection": {
        "candidate_count": len(ACTS),
        "selected_count": len(selected),
        "rejected_count": len(ACTS) - len(selected),
        "selected_ids": [a["id"] for a in selected],
        "rejected": {a["id"]: a["decision_reason"] for a in ACTS if a["decision"] == "未入选"},
        "standalone": {a["id"]: {"inc_gmv": a["inc_gmv"], "budget": a["budget"], "roi": a["roi"], "decision": a["decision"]} for a in ACTS},
    },
    "gmv_chain": {
        "base_gmv": TOTALS["base_gmv"], "plan_gmv": TOTALS["plan_gmv"], "incremental_gmv": TOTALS["inc_gmv"],
        "uv": TOTALS["plan_uv"], "orders": TOTALS["orders"], "conversion": TOTALS["cr"], "aov": TOTALS["aov"], "attainment": TOTALS["attain"],
        "phase": {p["phase"]: {"target": p["target_gmv"], "base": p["base_gmv"], "increment": p["inc_gmv"], "plan": p["plan_gmv"], "attainment": p["attain"], "uv": p["plan_uv"], "orders": p["orders"], "cr": p["cr"], "aov": p["aov"]} for p in PHASES},
    },
    "budget": {
        "cap": TOTAL_BUDGET_CAP, "used": TOTALS["budget"], "remaining": TOTAL_BUDGET_CAP - TOTALS["budget"],
        "fixed": TOTALS["fixed_cost"], "traffic": TOTALS["traffic_cost"], "subsidy": TOTALS["subsidy_cost"],
        "incremental_uv": TOTALS["inc_uv"], "uv_cost": TOTALS["uv_cost"], "roi_calendar": TOTALS["roi"], "roi_standalone_sum": TOTALS["standalone_roi"],
        "phase_used": {p["phase"]: p["budget_used"] for p in PHASES}, "phase_envelope": {p["phase"]: p["budget_envelope"] for p in PHASES},
    },
    "operations": {
        "members": TOTALS["members"], "reviews": TOTALS["reviews"], "repeat_orders": TOTALS["repeat_orders"], "repeat_share": TOTALS["repeat_orders"] / TOTALS["orders"],
        "sellthrough": TOTALS["sellthrough"], "units_sold": TOTALS["units_sold"], "inventory_units": TOTALS["inventory_units"],
        "margin_amount": TOTALS["margin_amt"], "margin_rate": TOTALS["margin_rate"],
    },
    "category": {c["cat"]: {"role": c["role"], "gmv": c["gmv"], "share": c["share"], "units": c["units"], "inventory": c["inventory"], "sellthrough": c["sellthrough"], "margin_amt": c["margin_amt"]} for c in cat_rows},
    "gates": {g["gate"]: {"date": g["date"], "status": g["status"], "checks": g["check_rows"], "unlock": g["unlock"], "fail_action": g["fail_action"]} for g in gate_rows},
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print(f"{TID}: attachments=5 deliverable=1 selected={len(selected)}/{len(ACTS)} plan_gmv={TOTALS['plan_gmv']:.2f} target={TOTAL_TARGET_GMV:.2f} budget={TOTALS['budget']:.2f} roi={TOTALS['roi']:.2f}")
