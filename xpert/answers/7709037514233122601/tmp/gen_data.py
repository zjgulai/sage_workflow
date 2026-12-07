#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037514233122601 直播场控运营工作流 > 监控直播在线流量（P1，meta_hit=true）
场景：棉朵BloomBaby双11大促跨平台流量监控。抖音/天猫/快手各4场，
核心机制为三指标达成率、红/黄预警、流量中断检测、锯齿/跳水/平稳/爬坡曲线分型、
跨平台对比与大促处置建议。产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
"""
import json
import math
import os
import random
import sys
from collections import Counter

sys.dont_write_bytecode = True
import openpyxl  # noqa: E402

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all, write_title  # noqa: E402

TID = "7709037514233122601"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
WINDOW = "2025-11-10~2025-11-11"
REPORT_DATE = "2025-11-12"
SAMPLE_MINUTES = 5
N_SAMPLES = 49  # 0~240分钟，含端点

# target 是平台大促目标输入；uv_ratio/peak_level/curve seed 是构造批次明细所需的原始输入；所有最终达成率、预警、形态和统计均由明细重算。
SESSIONS = [
    {"sid": "DY-D11-1110-EVE", "platform": "抖音", "date": "2025-11-10", "slot": "预热晚场", "start": "20:00", "theme": "纸尿裤囤货预热", "shape": "climbing", "severity": "", "drop_i": 23, "seed": 511, "peak_level": 5200, "uv_ratio": 5.9, "target": {"uv": 15350, "avg": 2700, "peak": 4900}, "interruption_expected": 0},
    {"sid": "DY-D11-1111-MOR", "platform": "抖音", "date": "2025-11-11", "slot": "巅峰早场", "start": "08:00", "theme": "奶粉辅食早场囤货", "shape": "dive", "severity": "hard", "drop_i": 22, "seed": 612, "peak_level": 5000, "uv_ratio": 5.7, "target": {"uv": 22550, "avg": 4450, "peak": 6100}, "interruption_expected": 1},
    {"sid": "DY-D11-1111-AFT", "platform": "抖音", "date": "2025-11-11", "slot": "巅峰午后场", "start": "14:00", "theme": "洗护玩具连单专场", "shape": "sawtooth", "severity": "", "drop_i": 23, "seed": 713, "peak_level": 6800, "uv_ratio": 5.6, "target": {"uv": 23350, "avg": 4250, "peak": 6750}, "interruption_expected": 0},
    {"sid": "DY-D11-1111-EVE", "platform": "抖音", "date": "2025-11-11", "slot": "巅峰晚场", "start": "20:00", "theme": "全品类压轴冲刺", "shape": "stable", "severity": "", "drop_i": 23, "seed": 814, "peak_level": 9800, "uv_ratio": 6.1, "target": {"uv": 35750, "avg": 6150, "peak": 8850}, "interruption_expected": 0},
    {"sid": "TM-D11-1110-EVE", "platform": "天猫", "date": "2025-11-10", "slot": "预热晚场", "start": "20:00", "theme": "会员预售尾款提醒", "shape": "stable", "severity": "", "drop_i": 23, "seed": 521, "peak_level": 4100, "uv_ratio": 6.4, "target": {"uv": 16950, "avg": 2650, "peak": 3850}, "interruption_expected": 0},
    {"sid": "TM-D11-1111-MOR", "platform": "天猫", "date": "2025-11-11", "slot": "巅峰早场", "start": "08:00", "theme": "纸尿裤会员早鸟场", "shape": "climbing", "severity": "", "drop_i": 23, "seed": 622, "peak_level": 5400, "uv_ratio": 6.0, "target": {"uv": 17400, "avg": 2800, "peak": 4800}, "interruption_expected": 0},
    {"sid": "TM-D11-1111-AFT", "platform": "天猫", "date": "2025-11-11", "slot": "巅峰午后场", "start": "14:00", "theme": "奶粉辅食会员专场", "shape": "dive", "severity": "soft", "drop_i": 25, "seed": 723, "peak_level": 5300, "uv_ratio": 6.2, "target": {"uv": 24450, "avg": 4250, "peak": 5500}, "interruption_expected": 0},
    {"sid": "TM-D11-1111-EVE", "platform": "天猫", "date": "2025-11-11", "slot": "巅峰晚场", "start": "20:00", "theme": "跨店满减压轴场", "shape": "sawtooth", "severity": "", "drop_i": 23, "seed": 824, "peak_level": 7700, "uv_ratio": 6.3, "target": {"uv": 26450, "avg": 4350, "peak": 7550}, "interruption_expected": 0},
    {"sid": "KS-D11-1110-EVE", "platform": "快手", "date": "2025-11-10", "slot": "预热晚场", "start": "20:00", "theme": "老铁亲子囤货预热", "shape": "climbing", "severity": "", "drop_i": 23, "seed": 531, "peak_level": 3100, "uv_ratio": 6.8, "target": {"uv": 13100, "avg": 1850, "peak": 3150}, "interruption_expected": 0},
    {"sid": "KS-D11-1111-MOR", "platform": "快手", "date": "2025-11-11", "slot": "巅峰早场", "start": "08:00", "theme": "纸尿裤早场秒杀", "shape": "stable", "severity": "", "drop_i": 23, "seed": 632, "peak_level": 3800, "uv_ratio": 6.6, "target": {"uv": 16650, "avg": 2550, "peak": 3750}, "interruption_expected": 0},
    {"sid": "KS-D11-1111-AFT", "platform": "快手", "date": "2025-11-11", "slot": "巅峰午后场", "start": "14:00", "theme": "洗护玩具老铁专场", "shape": "sawtooth", "severity": "", "drop_i": 23, "seed": 733, "peak_level": 4100, "uv_ratio": 6.4, "target": {"uv": 20100, "avg": 2900, "peak": 4650}, "interruption_expected": 0},
    {"sid": "KS-D11-1111-EVE", "platform": "快手", "date": "2025-11-11", "slot": "巅峰晚场", "start": "20:00", "theme": "大促收尾冲刺场", "shape": "dive", "severity": "hard", "drop_i": 23, "seed": 834, "peak_level": 5200, "uv_ratio": 6.2, "target": {"uv": 26850, "avg": 4850, "peak": 6100}, "interruption_expected": 1},
]

SHAPE_GAMMA = {"stable": 2.0, "climbing": 1.4, "sawtooth": 2.0, "dive": 2.0}
SHAPE_CN = {"stable": "平稳型", "climbing": "爬坡型", "sawtooth": "锯齿型", "dive": "跳水型"}
SEV_ORDER = {"达标": 0, "黄色预警": 1, "红色预警": 2}


def mm(time_text):
    h, m = map(int, time_text.split(":"))
    return h * 60 + m


def clock_text(start_minutes, elapsed):
    total = start_minutes + elapsed
    return f"{total // 60:02d}:{total % 60:02d}"


def round_to(x, base):
    return int(round(x / base)) * base


def raw_pattern(shape, seed, severity, drop_i):
    """生成归一化前的确定性曲线形状。drop_i 为5分钟采样点序号。"""
    rnd = random.Random(seed)
    vals = []
    for i in range(N_SAMPLES):
        u = i / (N_SAMPLES - 1)
        noise = rnd.uniform(-0.012, 0.012)
        if shape == "stable":
            v = 0.47 + 0.025 * math.sin(2 * math.pi * (1.7 * u + 0.15))
            v += 0.28 * math.exp(-((u - 0.43) / 0.17) ** 2)
            v += 0.20 * math.exp(-((u - 0.73) / 0.14) ** 2)
        elif shape == "climbing":
            v = 0.25 + 0.58 * u
            v += 0.12 * math.exp(-((u - 0.82) / 0.18) ** 2)
            v += 0.012 * math.sin(2 * math.pi * (1.4 * u))
        elif shape == "sawtooth":
            tri = 1 - abs((u * 8) % 2 - 1)
            v = 0.43 + 0.27 * tri + 0.08 * math.exp(-((u - 0.66) / 0.22) ** 2)
        elif shape == "dive":
            v = 0.47 + 0.24 * math.exp(-((u - 0.38) / 0.17) ** 2)
            v += 0.18 * math.exp(-((u - 0.76) / 0.15) ** 2)
            v += 0.02 * math.sin(2 * math.pi * (1.6 * u))
            if severity == "hard":
                if drop_i <= i <= drop_i + 2:
                    v *= 0.60
                elif drop_i + 3 <= i <= drop_i + 4:
                    v *= 0.95
            elif severity == "soft":
                if drop_i <= i <= drop_i + 2:
                    v *= 0.84
                elif drop_i + 3 <= i <= drop_i + 4:
                    v *= 0.96
        else:
            raise ValueError(shape)
        vals.append(max(0.02, v + noise))
    mx = max(vals)
    gamma = SHAPE_GAMMA[shape]
    return [(v / mx) ** gamma for v in vals]


def curve_for(sess):
    pat = raw_pattern(sess["shape"], sess["seed"], sess["severity"], sess["drop_i"])
    vals = [int(round(x * sess["peak_level"])) for x in pat]
    assert max(vals) == sess["peak_level"], (sess["sid"], max(vals), sess["peak_level"])
    start = mm(sess["start"])
    rows = []
    for i, v in enumerate(vals):
        elapsed = i * SAMPLE_MINUTES
        rows.append({
            "sid": sess["sid"], "platform": sess["platform"], "date": sess["date"],
            "slot": sess["slot"], "sample_index": i + 1, "elapsed_min": elapsed,
            "clock": clock_text(start, elapsed), "online": int(v),
        })
    return rows


def level(rate):
    if rate < 80:
        return "红色预警"
    if rate < 100:
        return "黄色预警"
    return "达标"


def interruptions(vals):
    """LT-004：相邻采样跌幅≥40%，且低位连续≥2个采样点低于跌前值60%。"""
    out = []
    i = 1
    while i < len(vals):
        prev = vals[i - 1]
        drop = (prev - vals[i]) / prev if prev else 0
        if drop >= 0.40:
            j = i
            cnt = 0
            while j < len(vals) and vals[j] < prev * 0.60:
                cnt += 1
                j += 1
            if cnt >= 2:
                out.append({
                    "before_index": i - 1, "low_index": i, "low_count": cnt,
                    "before": prev, "low": vals[i], "drop_pct": drop * 100,
                    "end_index": j - 1,
                })
            i = j
        else:
            i += 1
    return out


def shape_metrics(vals):
    """按附件04公开口径计算曲线形态。优先级：跳水→锯齿→爬坡→平稳。"""
    dive = None
    max_drop = 0.0
    max_drop_i = 0
    for i in range(1, len(vals)):
        prev = vals[i - 1]
        drop = (prev - vals[i]) / prev if prev else 0
        if drop > max_drop:
            max_drop = drop
            max_drop_i = i
        post = vals[i:min(len(vals), i + 3)]
        if drop >= 0.30 and sum(post) / len(post) <= prev * 0.74 and dive is None:
            low_count = 0
            for x in vals[i:]:
                if x <= prev * 0.74:
                    low_count += 1
                else:
                    break
            dive = {"index": i, "drop_pct": drop * 100, "post_ratio_pct": (sum(post) / len(post)) / prev * 100, "low_count": low_count}

    sm = []
    for i in range(len(vals)):
        seg = vals[max(0, i - 1):min(len(vals), i + 2)]
        sm.append(sum(seg) / len(seg))
    turns = 0
    last_sign = 0
    abs_steps = []
    for i in range(1, len(sm)):
        d = (sm[i] - sm[i - 1]) / sm[i - 1] if sm[i - 1] else 0
        abs_steps.append(abs(d))
        sign = 1 if d >= 0.018 else (-1 if d <= -0.018 else 0)
        if sign:
            if last_sign and sign != last_sign:
                turns += 1
            last_sign = sign
    mean_abs_step = sum(abs_steps) / len(abs_steps) * 100

    first_mean = sum(vals[6:12]) / 6
    last_mean = sum(vals[-6:]) / 6
    end_start_ratio = last_mean / first_mean if first_mean else 0
    n = len(vals)
    xm = (n - 1) / 2
    ym = sum(vals) / n
    den = sum((x - xm) ** 2 for x in range(n))
    slope = sum((x - xm) * (y - ym) for x, y in enumerate(vals)) / den

    if dive:
        shape = "跳水型"
    elif turns >= 7 and mean_abs_step >= 1.8:
        shape = "锯齿型"
    elif end_start_ratio >= 1.18 and slope > 0:
        shape = "爬坡型"
    else:
        shape = "平稳型"
    return {
        "shape": shape, "turns": turns, "mean_abs_step_pct": mean_abs_step,
        "first_mean": first_mean, "last_mean": last_mean,
        "end_start_ratio": end_start_ratio, "slope": slope,
        "max_drop_pct": max_drop * 100, "max_drop_i": max_drop_i,
        "dive": dive,
    }


def write_table(wb, sheet_name, title, headers, rows, widths):
    if len(wb.worksheets) == 1 and wb.active.title == "Sheet" and wb.active.max_row == 1:
        ws = wb.active
        ws.title = sheet_name
    else:
        ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    for r, row in enumerate(rows, 4):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, 3)
    ws.freeze_panes = "A4"
    return ws


def save_wb(wb, path):
    wb.save(path)


# ---------- 1. 生成曲线与场次明细 ----------
all_curve_rows = []
session_calc = []
for sess in SESSIONS:
    rows = curve_for(sess)
    all_curve_rows.extend(rows)
    vals = [r["online"] for r in rows]
    times = [r["clock"] for r in rows]
    avg = round(sum(vals) / len(vals), 1)
    avg_int = int(round(avg))
    peak = max(vals)
    peak_i = max(range(len(vals)), key=lambda i: vals[i])
    tail_avg = round(sum(vals[-6:]) / 6, 1)
    uv = round_to(avg * sess["uv_ratio"], 10)
    target = dict(sess["target"])
    rates = {
        "uv": uv / target["uv"] * 100,
        "avg": avg_int / target["avg"] * 100,
        "peak": peak / target["peak"] * 100,
    }
    levels = {k: level(v) for k, v in rates.items()}
    overall = max(levels.values(), key=lambda x: SEV_ORDER[x])
    sm = shape_metrics(vals)
    intr = interruptions(vals)
    for ev in intr:
        ev["before_time"] = times[ev["before_index"]]
        ev["low_time"] = times[ev["low_index"]]
        ev["end_time"] = times[ev["end_index"]]
    calc = dict(sess)
    calc.update({
        "curve": rows, "vals": vals, "times": times, "uv": uv, "avg": avg_int,
        "avg_exact": avg, "peak": peak, "peak_time": times[peak_i],
        "peak_pos_pct": (peak_i * SAMPLE_MINUTES) / 240 * 100,
        "tail_avg": tail_avg, "tail_peak_pct": tail_avg / peak * 100,
        "uv_avg_ratio": uv / avg_int, "peak_avg_ratio": peak / avg_int,
        "target": target, "rates": rates, "levels": levels, "overall": overall,
        "shape_metrics": sm, "shape_detected": sm["shape"], "interruptions": intr,
    })
    assert sm["shape"] == SHAPE_CN[sess["shape"]], (sess["sid"], sm["shape"], SHAPE_CN[sess["shape"]])
    assert len(intr) == sess["interruption_expected"], (sess["sid"], intr)
    session_calc.append(calc)

assert len(all_curve_rows) == len(SESSIONS) * N_SAMPLES

# ---------- 2. 汇总统计 ----------
status_counts = Counter(r["overall"] for r in session_calc)
shape_counts = Counter(r["shape_detected"] for r in session_calc)
platform_compare = {}
for platform in sorted({r["platform"] for r in session_calc}):
    rows = [r for r in session_calc if r["platform"] == platform]
    agg = {
        "sessions": len(rows),
        "actual_uv": sum(r["uv"] for r in rows),
        "target_uv": sum(r["target"]["uv"] for r in rows),
        "actual_avg": sum(r["avg"] for r in rows),
        "target_avg": sum(r["target"]["avg"] for r in rows),
        "actual_peak": sum(r["peak"] for r in rows),
        "target_peak": sum(r["target"]["peak"] for r in rows),
        "green": sum(1 for r in rows if r["overall"] == "达标"),
        "yellow": sum(1 for r in rows if r["overall"] == "黄色预警"),
        "red": sum(1 for r in rows if r["overall"] == "红色预警"),
        "interruptions": sum(len(r["interruptions"]) for r in rows),
        "shape_counts": dict(Counter(r["shape_detected"] for r in rows)),
    }
    agg["uv_rate"] = agg["actual_uv"] / agg["target_uv"] * 100
    agg["avg_rate"] = agg["actual_avg"] / agg["target_avg"] * 100
    agg["peak_rate"] = agg["actual_peak"] / agg["target_peak"] * 100
    agg["min_metric_rate"] = min(agg["uv_rate"], agg["avg_rate"], agg["peak_rate"])
    platform_compare[platform] = agg

ranked_platforms = sorted(platform_compare, key=lambda p: (platform_compare[p]["min_metric_rate"], platform_compare[p]["uv_rate"], platform_compare[p]["avg_rate"]), reverse=True)
for idx, p in enumerate(ranked_platforms, 1):
    platform_compare[p]["rank"] = idx

attention = []
for r in session_calc:
    reasons = []
    min_rate = min(r["rates"].values())
    if r["overall"] == "达标" and min_rate < 105:
        key = min(r["rates"], key=lambda k: r["rates"][k])
        metric_name = {"uv": "UV", "avg": "平均在线", "peak": "峰值在线"}[key]
        reasons.append(f"{metric_name}仅{r['rates'][key]:.1f}%")
    if r["uv_avg_ratio"] > 6.7:
        reasons.append(f"UV/平均在线{r['uv_avg_ratio']:.2f}偏高")
    if reasons:
        attention.append({"sid": r["sid"], "platform": r["platform"], "reason": "；".join(reasons), "overall": r["overall"]})

# ---------- 3. 附件01：场次流量汇总 ----------
wb = openpyxl.Workbook()
headers = ["场次编号", "日期", "平台", "场次时段", "开播时间", "时长(h)", "主题", "观看人次UV", "平均在线", "峰值在线", "峰值时点", "峰值位置%", "末30min均值", "末30min/峰值%", "UV/平均在线", "峰值/平均在线"]
rows = []
for r in session_calc:
    rows.append([r["sid"], r["date"], r["platform"], r["slot"], r["start"], 4.0, r["theme"], r["uv"], r["avg"], r["peak"], r["peak_time"], round(r["peak_pos_pct"], 1), round(r["tail_avg"], 1), round(r["tail_peak_pct"], 1), round(r["uv_avg_ratio"], 2), round(r["peak_avg_ratio"], 2)])
write_table(wb, "场次流量汇总", "附件01｜棉朵BloomBaby双11大促跨平台场次流量汇总", headers, rows, [20, 12, 10, 12, 10, 9, 24, 12, 10, 10, 10, 10, 12, 14, 12, 12])
write_table(wb, "字段字典", "附件01字段字典与取数口径", ["字段", "口径"], [
    ["观看人次UV", "平台累计进房去重人数；本题按平台报表口径给出，不由5分钟在线人数直接相加。"],
    ["平均在线", "附件02同一场次49个5分钟采样点在线人数算术平均，四舍五入到整数。"],
    ["峰值在线", "附件02同一场次49个采样点在线人数最大值。"],
    ["峰值位置%", "峰值采样点开播后分钟数÷240×100%。"],
    ["末30min均值", "最后6个采样点在线人数均值。"],
    ["UV/平均在线", "观看人次UV÷平均在线，用于观察进房宽度与留存粘性；本批6.7~7.0为关注带，>7.0为明显低效。"],
], [18, 96])
write_table(wb, "批次说明", "监控批次说明", ["项目", "内容"], [
    ["品牌", BRAND], ["监控窗口", WINDOW], ["报告基准日", REPORT_DATE],
    ["平台覆盖", "抖音/天猫/快手，每平台4场，共12场。"],
    ["场次结构", "2025-11-10预热晚场；2025-11-11巅峰早场/午后场/晚场。"],
    ["采样粒度", "每场240分钟，5分钟一个采样点，含开播与收播端点，共49点/场。"],
], [18, 96])
save_wb(wb, os.path.join(ATT, "附件01_大促跨平台场次流量汇总.xlsx"))

# ---------- 4. 附件02：五分钟在线曲线明细 ----------
wb = openpyxl.Workbook()
headers = ["场次编号", "日期", "平台", "场次时段", "采样序号", "开播后分钟", "时点", "在线人数"]
rows = [[r["sid"], r["date"], r["platform"], r["slot"], r["sample_index"], r["elapsed_min"], r["clock"], r["online"]] for r in all_curve_rows]
write_table(wb, "在线曲线明细", "附件02｜5分钟在线曲线明细（49点×12场）", headers, rows, [20, 12, 10, 12, 10, 12, 10, 10])
wide_headers = ["采样序号", "开播后分钟"] + [r["sid"] for r in session_calc]
wide_rows = []
for i in range(N_SAMPLES):
    row = [i + 1, i * SAMPLE_MINUTES]
    for r in session_calc:
        row.append(r["vals"][i])
    wide_rows.append(row)
write_table(wb, "宽表对照", "附件02宽表对照（列=场次）", wide_headers, wide_rows, [10, 12] + [13] * len(session_calc))
write_table(wb, "采样口径", "附件02采样口径", ["项目", "口径"], [
    ["采样频率", "5分钟；0分钟为开播点，240分钟为收播点。"],
    ["样本量", "每场49点，12场共588点。"],
    ["复算关系", "附件01平均在线=本附件49点均值；峰值在线=本附件49点最大值。"],
    ["缺口处理", "本批监控数据无缺失采样；平台报表与监控后台允许±2%以内四舍五入差。"],
], [18, 96])
save_wb(wb, os.path.join(ATT, "附件02_五分钟在线曲线明细.xlsx"))

# ---------- 5. 附件03：目标与预警规则 ----------
wb = openpyxl.Workbook()
headers = ["场次编号", "平台", "场次时段", "UV目标", "平均在线目标", "峰值在线目标", "目标设定依据"]
rows = []
for r in session_calc:
    rows.append([r["sid"], r["platform"], r["slot"], r["target"]["uv"], r["target"]["avg"], r["target"]["peak"], "平台大促目标矩阵×场次时段系数；按5分钟采样口径校准"])
write_table(wb, "平台场次目标", "附件03｜双11大促平台×时段流量目标", headers, rows, [20, 10, 12, 12, 14, 14, 54])
write_table(wb, "预警规则", "红/黄预警与统计规则", ["规则编号", "规则", "判定/公式", "边界说明"], [
    ["FT-BP-01", "目标匹配", "按场次编号匹配平台×时段目标，不得跨平台套用。", "同一平台不同时段目标不同。"],
    ["FT-BP-02", "三指标达成率", "达成率=实际值÷对应目标×100%，报告保留1位小数。", "UV、平均在线、峰值在线分别计算。"],
    ["FT-BP-03", "单指标预警", "达成率<80%=红色预警；80%~<100%=黄色预警；≥100%=达标。", "80.0%含黄色，100.0%含达标。"],
    ["FT-BP-04", "综合预警", "综合预警取三指标最高严重度：红>黄>达标。", "一个红色指标即全场红色。"],
    ["FT-BP-05", "跨平台对比", "平台聚合达成率=该平台4场实际值合计÷目标合计×100%。", "4场时长一致，禁止简单平均不同分母的百分比。"],
    ["FT-BP-06", "事件独立", "流量中断事件独立列示，不把事件直接等同于红/黄预警。", "预警看目标达成，事件看曲线陡降。"],
    ["FT-BP-07", "关注项", "综合达标但最低单项达成率<105%，或任意场次UV/平均在线>6.7，列入关注项。", "关注项不是预警；预警场次也可同时携带关注项。"],
    ["FT-BP-08", "平台排名", "按平台三项聚合达成率中的最低项降序排名；最低项相同时依次比较UV聚合达成率、平均在线聚合达成率。", "排名用于增量预算优先级，不替代逐场预警。"],
], [12, 18, 58, 42])
write_table(wb, "目标矩阵说明", "目标矩阵说明", ["维度", "说明"], [
    ["平台差异", "目标按平台人群盘、会员基础和历史上座设置，不做绝对高低排序；抖音巅峰晚场最高，天猫会员盘稳定，快手晚间UV目标较高但在线目标低于抖音。"],
    ["时段差异", "同一平台内11月11日晚场目标最高；11月10日预热晚场目标最低。"],
    ["大促差异", "大促考核跨平台资源效率和中断恢复，不止单房间日播达成。"],
], [18, 100])
save_wb(wb, os.path.join(ATT, "附件03_大促流量目标与预警规则.xlsx"))

# ---------- 6. 附件04：形态分型与中断检测 ----------
wb = openpyxl.Workbook()
write_table(wb, "形态分型规则", "附件04｜曲线形态分型规则（优先级自上而下）", ["优先级", "形态", "判定条件", "输出证据"], [
    [1, "跳水型", "任一相邻5分钟采样点跌幅≥30%，且当前点起最多3点均值≤跌前点74%。", "跌前点、低点、跌幅%、持续低位点数、低位结束点。"],
    [2, "锯齿型", "3点滑动均值序列的有效转向次数≥7，且平均绝对步幅≥1.8%。", "转向次数、平均绝对步幅%、主要脉冲时点。"],
    [3, "爬坡型", "末6点均值÷开播后30~55分钟6点均值≥1.18，且线性斜率>0。", "首段均值、末段均值、末/首比例、斜率。"],
    [4, "平稳型", "不满足跳水、锯齿、爬坡任一条件。", "波动范围、末/首比例、最大单点跌幅。"],
], [10, 12, 76, 52])
write_table(wb, "中断检测规则", "LT-004 流量中断事件检测", ["规则项", "口径"], [
    ["触发跌幅", "相邻采样点在线人数跌幅≥40%。"],
    ["持续条件", "自低点起连续≥2个采样点低于跌前点60%。"],
    ["事件起止", "起点为跌前采样点；低点为首个触发采样点；低位结束点为最后一个低于60%的采样点。"],
    ["与跳水型关系", "跳水型是曲线形态；LT-004是事件。跳水跌幅未达40%或持续不足时，只判跳水型，不判中断事件。跳水低位点数按74%形态阈值计，LT-004低位点数按60%事件阈值计，二者不可混用。"],
    ["证据留痕", "必须引用场次、跌前时点、跌前在线、低点时点、低点在线、跌幅%、低位点数。"],
], [18, 104])
write_table(wb, "指标字典", "形态指标字典", ["指标", "解释"], [
    ["有效转向次数", "3点滑动均值相邻变化率≥+1.8%记上升，≤-1.8%记下降；方向由升转降或由降转升计1次。"],
    ["平均绝对步幅", "3点滑动均值相邻变化率绝对值的算术平均，报告保留1位小数。"],
    ["末/首比例", "末6点均值÷开播后30~55分钟6点均值。"],
    ["峰值位置", "峰值出现时点距开播分钟÷240×100%。大促高峰通常落在40%~85%。"],
], [18, 104])
save_wb(wb, os.path.join(ATT, "附件04_曲线形态分型与中断检测口径.xlsx"))

# ---------- 7. 附件05：处置动作库与输出要求 ----------
wb = openpyxl.Workbook()
write_table(wb, "处置动作矩阵", "附件05｜大促流量处置动作矩阵", ["触发情形", "大促处置动作", "责任角色", "时限", "与日播差异"], [
    ["综合红色预警", "冻结低效加投；启用备用流量包；平台经理、投放、主播三方15分钟联合会诊；优先保晚场高峰库存讲解时段。", "场控组长+投放负责人", "15分钟", "日播通常下一场复盘；大促必须当场抢救并跨平台调配。"],
    ["综合黄色预警", "保持预算不盲目追加；检查下一2个采样点；调整福利节拍和进房钩子。", "直播运营专员", "10分钟", "日播可观察半场的波动，在大促要压缩到10分钟。"],
    ["LT-004中断事件", "检查推流、网络、平台审核、广告计划暂停和账号健康；切换备用网络/备用直播间；恢复后连续3点复核。", "场控组长+技术支持", "5分钟", "日播重恢复，大促还要同步跨平台承接和客服口径。"],
    ["跳水型但未达中断", "核对付费流量脉冲结束、主播换品空档、优惠券库存；不登记中断，但登记形态风险。", "流量运营", "10分钟", "大促需区分技术中断与预算脉冲收尾。"],
    ["锯齿型", "把广告刷新、秒杀、抽奖、主播讲品高潮排成固定节拍；削峰填谷，避免预算集中瞬耗。", "流量运营+主播", "下一个脉冲周期", "日播可接受自然波动；大促锯齿代表资源节拍失控。"],
    ["爬坡型", "保留当前进房结构，高潮库存不提前释放；在末段高峰前完成主推品讲解。", "排品专员+主播", "30分钟", "大促爬坡意味着后发峰值，需要跨时段库存保护。"],
    ["平稳型", "在无趋势风险时增加受控脉冲；不盲目改价或换主播。", "直播运营专员", "30分钟", "日播平稳可接受；大促平稳高热是好盘，平稳低热需激活。"],
], [20, 72, 20, 14, 54])
write_table(wb, "跨平台协同规则", "跨平台协同规则", ["场景", "协同规则"], [
    ["平台预算再分配", "红色平台不得直接停摆；先把下一时段10%~15%的增量预算移到综合表现更强的平台，保留基础承接。"],
    ["同时段对比", "同一时段横向比较三平台达成率和形态，识别平台性问题而非主播个体差异。"],
    ["晚场保护", "巅峰晚场目标最高；白天红色/黄色场次的学习必须转化为晚场预案。"],
    ["证据同步", "中断事件截图、广告计划状态、推流日志与客服口径在同一大促战报群留痕。"],
], [20, 104])
write_table(wb, "输出要求", "监控报告输出要求", ["模块", "必须包含"], [
    ["场次达成判定", "12场×UV/平均在线/峰值在线目标、实际、达成率、单指标档位、综合预警。"],
    ["跨平台对比", "抖音/天猫/快手聚合实际、目标、达成率、预警场次分布、形态分布、排名。"],
    ["形态分型", "每场唯一形态；锯齿/跳水/平稳/爬坡必须有量化证据。"],
    ["预警与事件", "红/黄清单、LT-004事件、关注项分开列示。"],
    ["处置建议", "建议须落到场次/平台、责任角色、时限和大促资源动作，不得只写加强监控。"],
], [18, 110])
save_wb(wb, os.path.join(ATT, "附件05_大促处置动作库与输出要求.xlsx"))

# ---------- 8. 交付物 ----------
wb = openpyxl.Workbook()
summary_rows = [
    ["监控窗口", WINDOW, "抖音/天猫/快手各4场，共12场；每场49个5分钟采样点。"],
    ["综合预警分布", f"达标{status_counts['达标']}场/黄色{status_counts['黄色预警']}场/红色{status_counts['红色预警']}场", "红色场次集中在抖音巅峰早场、快手巅峰午后场、快手巅峰晚场。"],
    ["流量中断事件", f"{sum(len(r['interruptions']) for r in session_calc)}起", "抖音巅峰早场与快手巅峰晚场各1起；天猫午后场为跳水型但未达中断阈值。"],
    ["曲线形态分布", "；".join(f"{k}{shape_counts[k]}场" for k in ["爬坡型", "锯齿型", "平稳型", "跳水型"]), "四类形态各3场，可用于横向比较资源节拍。"],
    ["平台排名", " > ".join(ranked_platforms), "按三指标聚合达成率最低项排序。"],
]
write_table(wb, "结论摘要", "棉朵BloomBaby双11大促跨平台直播在线流量监控报告｜结论摘要", ["主题", "结论", "说明"], summary_rows, [18, 40, 90])

headers = ["场次编号", "平台", "场次时段", "UV实际/目标", "UV达成率%", "平均在线实际/目标", "平均在线达成率%", "峰值实际/目标", "峰值达成率%", "综合预警", "单指标档位"]
rows = []
for r in session_calc:
    rows.append([r["sid"], r["platform"], r["slot"], f"{r['uv']}/{r['target']['uv']}", round(r["rates"]["uv"], 1), f"{r['avg']}/{r['target']['avg']}", round(r["rates"]["avg"], 1), f"{r['peak']}/{r['target']['peak']}", round(r["rates"]["peak"], 1), r["overall"], f"UV:{r['levels']['uv']}；平均:{r['levels']['avg']}；峰值:{r['levels']['peak']}"])
write_table(wb, "场次达成判定", "场次三指标达成判定", headers, rows, [20, 10, 12, 16, 12, 20, 16, 18, 14, 12, 40])

headers = ["平台", "排名", "UV实际/目标", "UV达成率%", "平均在线实际/目标", "平均达成率%", "峰值实际/目标", "峰值达成率%", "达标/黄/红", "中断事件", "形态分布"]
rows = []
for p in ranked_platforms:
    a = platform_compare[p]
    rows.append([p, a["rank"], f"{a['actual_uv']}/{a['target_uv']}", round(a["uv_rate"], 1), f"{a['actual_avg']}/{a['target_avg']}", round(a["avg_rate"], 1), f"{a['actual_peak']}/{a['target_peak']}", round(a["peak_rate"], 1), f"{a['green']}/{a['yellow']}/{a['red']}", a["interruptions"], "；".join(f"{k}{v}" for k, v in a["shape_counts"].items())])
write_table(wb, "跨平台对比", "抖音/天猫/快手跨平台聚合对比", headers, rows, [10, 8, 20, 12, 24, 12, 20, 12, 14, 10, 46])

headers = ["场次编号", "平台", "形态", "有效转向次数", "平均绝对步幅%", "末/首比例", "最大单点跌幅%", "跳水低位点数", "峰值位置%", "末30min/峰值%", "形态解释"]
rows = []
shape_explain = {
    "平稳型": "无持续趋势，无高频脉冲，无跳水；适合用受控福利脉冲激活。",
    "爬坡型": "末段显著高于首段且斜率为正；后发高峰明显，需保护高潮库存。",
    "锯齿型": "多次上升/下降转向，资源脉冲节拍明显；需削峰填谷。",
    "跳水型": "存在单点急跌和低位持续；须区分技术中断与预算脉冲收尾。",
}
for r in session_calc:
    m = r["shape_metrics"]
    dive_low_count = m["dive"]["low_count"] if m["dive"] else "—"
    rows.append([r["sid"], r["platform"], r["shape_detected"], m["turns"], round(m["mean_abs_step_pct"], 1), round(m["end_start_ratio"], 2), round(m["max_drop_pct"], 1), dive_low_count, round(r["peak_pos_pct"], 1), round(r["tail_peak_pct"], 1), shape_explain[r["shape_detected"]]])
write_table(wb, "曲线形态分型", "曲线形态分型与量化证据", headers, rows, [20, 10, 10, 14, 16, 12, 16, 14, 12, 15, 62])

headers = ["类型", "场次/平台", "证据", "判定", "处置优先级"]
rows = []
for r in session_calc:
    if r["overall"] in ("红色预警", "黄色预警"):
        worst = min(r["rates"], key=lambda k: r["rates"][k])
        rows.append([r["overall"], f"{r['sid']}｜{r['platform']}", f"最低项{ {'uv':'UV','avg':'平均在线','peak':'峰值在线'}[worst] }达成率{r['rates'][worst]:.1f}%", r["overall"], "P1" if r["overall"] == "红色预警" else "P2"])
for r in session_calc:
    for ev in r["interruptions"]:
        rows.append(["流量中断事件", f"{r['sid']}｜{r['platform']}", f"{ev['before_time']} {ev['before']}人→{ev['low_time']} {ev['low']}人，跌幅{ev['drop_pct']:.1f}%，低位{ev['low_count']}点", "LT-004成立", "P0"])
for a in attention:
    rows.append(["关注项", f"{a['sid']}｜{a['platform']}", a["reason"], a["overall"], "P3"])
write_table(wb, "预警与中断事件", "红/黄预警、流量中断事件与关注项", headers, rows, [16, 28, 74, 16, 12])

headers = ["优先级", "对象", "问题/机会", "大促处置建议", "责任角色", "时限"]
rows = []
for r in session_calc:
    if r["overall"] == "红色预警":
        rows.append(["P1", r["sid"], "综合红色预警", "冻结低效加投并启用备用流量包；投放、平台经理、主播15分钟联合会诊；将下一时段10%~15%增量预算转向排名更高平台，同时保留本直播间基础承接。", "场控组长+投放负责人", "15分钟"])
    elif r["overall"] == "黄色预警":
        rows.append(["P2", r["sid"], "综合黄色预警", "不盲目追加预算；连续观察下一2个采样点，调整进房钩子、福利节拍与主推品讲解顺序。", "直播运营专员", "10分钟"])
    if r["interruptions"]:
        rows.append(["P0", r["sid"], "LT-004流量中断", "检查推流、网络、平台审核、广告计划暂停和账号健康；5分钟切换备用网络/备用直播间；恢复后连续3点复核并同步客服口径。", "场控组长+技术支持", "5分钟"])
    if r["shape_detected"] == "锯齿型":
        rows.append(["P2", r["sid"], "锯齿型脉冲", "重排广告刷新、秒杀、抽奖、讲品高潮节拍，削峰填谷，避免预算在同一脉冲内瞬耗。", "流量运营+主播", "下一脉冲周期"])
    elif r["shape_detected"] == "爬坡型":
        rows.append(["P3", r["sid"], "爬坡型后发高峰", "保留当前进房结构；高潮库存不提前释放，末段高峰前完成主推品讲解。", "排品专员+主播", "30分钟"])
    elif r["shape_detected"] == "平稳型":
        rows.append(["P3", r["sid"], "平稳型", "若在线高位稳定则保持节奏；若低于目标则增加受控福利脉冲，不改价、不换主播。", "直播运营专员", "30分钟"])
write_table(wb, "处置建议", "大促处置建议（与日播差异化）", headers, rows, [10, 20, 20, 92, 22, 16])

write_table(wb, "复算口径", "复算口径与自洽校验", ["项目", "结果"], [
    ["样本量", f"12场×49点={len(all_curve_rows)}个采样点"],
    ["三指标公式", "达成率=实际÷目标×100%；综合预警=三指标最高严重度。"],
    ["形态优先级", "跳水型→锯齿型→爬坡型→平稳型。"],
    ["中断事件", "相邻点跌幅≥40%且连续≥2点低于跌前值60%。"],
    ["跨平台聚合", "平台4场实际合计÷目标合计；不平均百分比。"],
    ["数据一致性", "附件01平均在线/峰值在线均可由附件02 5分钟采样明细重算。"],
], [20, 110])
save_wb(wb, os.path.join(DEL, "棉朵BloomBaby双11大促跨平台直播在线流量监控报告.xlsx"))

# ---------- 9. stats.json ----------
stats = {
    "tid": TID,
    "brand": BRAND,
    "window": WINDOW,
    "report_date": REPORT_DATE,
    "sample_minutes": SAMPLE_MINUTES,
    "n_sessions": len(session_calc),
    "n_samples_per_session": N_SAMPLES,
    "n_curve_rows": len(all_curve_rows),
    "status_counts": dict(status_counts),
    "shape_counts": dict(shape_counts),
    "interruption_event_count": sum(len(r["interruptions"]) for r in session_calc),
    "platform_compare": platform_compare,
    "ranked_platforms": ranked_platforms,
    "attention": attention,
    "sessions": [],
}
for r in session_calc:
    m = r["shape_metrics"]
    stats["sessions"].append({
        "sid": r["sid"], "platform": r["platform"], "date": r["date"], "slot": r["slot"],
        "theme": r["theme"], "uv": r["uv"], "avg": r["avg"], "peak": r["peak"],
        "target": r["target"], "rates": {k: round(v, 1) for k, v in r["rates"].items()},
        "levels": r["levels"], "overall": r["overall"], "shape": r["shape_detected"],
        "peak_time": r["peak_time"], "peak_pos_pct": round(r["peak_pos_pct"], 1),
        "tail_avg": round(r["tail_avg"], 1), "tail_peak_pct": round(r["tail_peak_pct"], 1),
        "uv_avg_ratio": round(r["uv_avg_ratio"], 2), "peak_avg_ratio": round(r["peak_avg_ratio"], 2),
        "turns": m["turns"], "mean_abs_step_pct": round(m["mean_abs_step_pct"], 1),
        "end_start_ratio": round(m["end_start_ratio"], 2),
        "max_drop_pct": round(m["max_drop_pct"], 1),
        "dive_low_count": m["dive"]["low_count"] if m["dive"] else 0,
        "dive_post_ratio_pct": round(m["dive"]["post_ratio_pct"], 1) if m["dive"] else None,
        "interruptions": [{k: (round(v, 1) if k == "drop_pct" else v) for k, v in ev.items()} for ev in r["interruptions"]],
    })
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print(f"{TID}: sessions={len(session_calc)} curve_rows={len(all_curve_rows)} status={dict(status_counts)} shapes={dict(shape_counts)} interruptions={stats['interruption_event_count']}")
print("platforms:", {p: round(platform_compare[p]["min_metric_rate"], 1) for p in ranked_platforms})
