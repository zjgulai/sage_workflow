#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037458022223657 直播场控运营工作流 > 监控直播在线流量（P1，meta_hit=true）
场景：棉朵BloomBaby 2025-10-20~2025-10-22 抖音/天猫/快手日播在线流量监控。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。所有统计均由明细重算。
"""
import json
import os
import sys
from datetime import datetime, timedelta

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all, write_title  # noqa: E402

TID = "7709037458022223657"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

WINDOW = "2025-10-20~2025-10-22"
REPORT_DATE = "2025-10-23"
SAMPLES = 16
DURATION_MIN = 150

TARGETS = {
    "DY-EVE": {"platform": "抖音", "online": 2400, "entry": 3.2, "retention": 42.0, "desc": "抖音晚场日播"},
    "TM-EVE": {"platform": "天猫", "online": 1050, "entry": 2.4, "retention": 48.0, "desc": "天猫晚场日播"},
    "KS-EVE": {"platform": "快手", "online": 780, "entry": 2.8, "retention": 45.0, "desc": "快手晚场日播"},
}

SHAPES = {
    "mid": [0.48, 0.62, 0.74, 0.86, 0.95, 1.04, 1.12, 1.18, 1.24, 1.20, 1.12, 1.02, 0.90, 0.78, 0.66, 0.55],
    "slow": [0.40, 0.50, 0.63, 0.76, 0.90, 1.03, 1.15, 1.24, 1.30, 1.27, 1.18, 1.05, 0.92, 0.80, 0.69, 0.58],
    "early": [0.60, 0.78, 0.95, 1.10, 1.25, 1.28, 1.20, 1.10, 1.00, 0.92, 0.85, 0.78, 0.70, 0.62, 0.55, 0.48],
    "late": [0.42, 0.52, 0.62, 0.72, 0.82, 0.92, 1.02, 1.12, 1.18, 1.23, 1.28, 1.24, 1.10, 0.92, 0.75, 0.60],
    "interrupt": [0.50, 0.66, 0.80, 0.92, 1.03, 1.12, 1.18, 1.24, 1.28, 0.38, 0.42, 1.08, 1.00, 0.88, 0.76, 0.62],
    "near": [0.50, 0.66, 0.80, 0.92, 1.03, 1.12, 1.18, 1.25, 1.30, 0.86, 0.92, 1.04, 0.96, 0.84, 0.72, 0.60],
}
SHAPE_LABEL = {
    "mid": "中峰型", "slow": "缓升中峰型", "early": "前场峰值型",
    "late": "后场峰值型", "interrupt": "中断恢复型", "near": "瞬时回落未中断型",
}

# sid,date,weekday,platform,pcode,stype,start,end,theme,shape,avg_seed,exposure,entries,ret_den,ret_num
SESSION_ROWS = [
    ("LIVE-DY-20251020-01", "2025-10-20", "周一", "抖音", "DY", "DY-EVE", "19:30", "22:00", "夜用纸尿裤囤货讲解", "mid", 2640, 250000, 8800, 7500, 3402),
    ("LIVE-TM-20251020-01", "2025-10-20", "周一", "天猫", "TM", "TM-EVE", "20:00", "22:30", "奶粉2段会员日播", "early", 1113, 150000, 3780, 2500, 1236),
    ("LIVE-KS-20251020-01", "2025-10-20", "周一", "快手", "KS", "KS-EVE", "19:00", "21:30", "洗护组合日常种草", "interrupt", 858, 110000, 3234, 2000, 783),
    ("LIVE-DY-20251021-01", "2025-10-21", "周二", "抖音", "DY", "DY-EVE", "19:30", "22:00", "纸尿裤尺码答疑专场", "slow", 2496, 240000, 7680, 5000, 2142),
    ("LIVE-TM-20251021-01", "2025-10-21", "周二", "天猫", "TM", "TM-EVE", "20:00", "22:30", "辅食机喂养演示", "slow", 1008, 140000, 3360, 2500, 960),
    ("LIVE-KS-20251021-01", "2025-10-21", "周二", "快手", "KS", "KS-EVE", "19:00", "21:30", "湿巾棉柔巾囤货日播", "mid", 819, 100000, 2800, 2000, 918),
    ("LIVE-DY-20251022-01", "2025-10-22", "周三", "抖音", "DY", "DY-EVE", "19:30", "22:00", "奶粉尿裤组合日播", "near", 2280, 260000, 6240, 6000, 2394),
    ("LIVE-TM-20251022-01", "2025-10-22", "周三", "天猫", "TM", "TM-EVE", "20:00", "22:30", "婴儿车出行装备讲解", "late", 1155, 155000, 4092, 3000, 1512),
    ("LIVE-KS-20251022-01", "2025-10-22", "周三", "快手", "KS", "KS-EVE", "19:00", "21:30", "玩具洗护联合日播", "late", 819, 105000, 3234, 2000, 945),
]

SOURCE_NAMES = ["推荐feed", "付费feed", "关注/粉丝", "搜索", "其他"]
SOURCE_MIX = {
    "DY": ([0.48, 0.26, 0.12, 0.08, 0.06], [2.6, 4.1, 5.4, 3.7, 2.0]),
    "TM": ([0.35, 0.18, 0.20, 0.18, 0.09], [2.0, 2.9, 3.3, 2.6, 1.7]),
    "KS": ([0.42, 0.16, 0.24, 0.08, 0.10], [2.4, 3.6, 3.9, 2.8, 1.8]),
}
COHORT_WINDOWS = ["开播0-30分钟", "开播31-60分钟", "开播61-90分钟", "开播91-120分钟", "开播121-145分钟"]
COHORT_WEIGHTS = [0.24, 0.23, 0.21, 0.18, 0.14]
COHORT_MULT = [1.08, 1.04, 1.00, 0.96, 0.90]


def parse_hm(text):
    return datetime.strptime(text, "%H:%M")


def hm(dt):
    return dt.strftime("%H:%M")


def allocate(total, weights):
    """按权重分配整数，误差用最大小数位补足，保证合计精确等于total。"""
    sw = sum(weights)
    raw = [total * w / sw for w in weights]
    vals = [int(x) for x in raw]
    rem = total - sum(vals)
    order = sorted(range(len(weights)), key=lambda i: raw[i] - vals[i], reverse=True)
    for k in range(rem):
        vals[order[k % len(order)]] += 1
    return vals


def scale_curve(weights, target_sum):
    return allocate(target_sum, weights)


def level(rate):
    if rate >= 100 - 1e-9:
        return "达标"
    if rate >= 80 - 1e-9:
        return "黄色"
    return "红色"


def prepare_sessions():
    out = []
    for row in SESSION_ROWS:
        sid, date, weekday, platform, pcode, stype, start, end, theme, shape, avg_seed, exposure, entries, ret_den, ret_num = row
        curve = scale_curve(SHAPES[shape], avg_seed * SAMPLES)
        start_dt = parse_hm(start)
        times = [hm(start_dt + timedelta(minutes=10 * i)) for i in range(SAMPLES)]
        peak = max(curve)
        peak_idx = curve.index(peak)
        avg_online = sum(curve) / len(curve)
        end30_avg = sum(curve[-3:]) / 3
        entry_rate = entries / exposure * 100
        retention_rate = ret_num / ret_den * 100
        target = TARGETS[stype]
        rates = {
            "online": avg_online / target["online"] * 100,
            "entry": entry_rate / target["entry"] * 100,
            "retention": retention_rate / target["retention"] * 100,
        }
        worst = min(rates.values())
        s = {
            "sid": sid, "date": date, "weekday": weekday, "platform": platform, "pcode": pcode,
            "stype": stype, "start": start, "end": end, "theme": theme, "shape": shape,
            "shape_label": SHAPE_LABEL[shape], "curve": curve, "times": times,
            "exposure": exposure, "entries": entries, "ret_den": ret_den, "ret_num": ret_num,
            "avg_online": round(avg_online, 2), "peak": peak, "peak_idx": peak_idx, "peak_time": times[peak_idx],
            "peak_pos": peak_idx / (SAMPLES - 1) * 100, "end30_avg": end30_avg,
            "end30_ratio": end30_avg / peak * 100, "entry_rate": entry_rate, "retention_rate": retention_rate,
            "rates": rates, "metric_levels": {k: level(v) for k, v in rates.items()},
            "overall": level(worst), "worst_rate": worst,
        }
        out.append(s)
    return out


SESSIONS = prepare_sessions()
SESSION_BY_ID = {s["sid"]: s for s in SESSIONS}


def detect_events(s):
    vals = s["curve"]
    events = []
    drops = []
    for i in range(1, len(vals)):
        prev, cur = vals[i - 1], vals[i]
        drop = (cur - prev) / prev * 100
        drops.append({"idx": i, "from_idx": i - 1, "from_time": s["times"][i - 1], "time": s["times"][i],
                      "from": prev, "to": cur, "drop_pct": -drop})
        if drop <= -40 and i + 1 < len(vals):
            threshold = prev * 0.60
            if cur <= threshold and vals[i + 1] <= threshold:
                recovery_idx = None
                for j in range(i + 1, len(vals)):
                    if vals[j] > threshold:
                        recovery_idx = j
                        break
                events.append({"start_idx": i, "low_end_idx": i + 1, "recovery_idx": recovery_idx,
                               "from_time": s["times"][i - 1], "time": s["times"][i],
                               "from": prev, "to": cur, "drop_pct": -drop,
                               "low_points": [(s["times"][i], vals[i]), (s["times"][i + 1], vals[i + 1])],
                               "threshold": threshold})
    max_drop = max(drops, key=lambda x: x["drop_pct"])
    return events, max_drop


for s in SESSIONS:
    s["events"], s["max_drop"] = detect_events(s)


def build_sources(s):
    if s["sid"] == "LIVE-DY-20251022-01":
        exposures = [126000, 61200, 32000, 22000, 18800]
        entries = [3100, 1120, 1120, 650, 250]
    else:
        weights, rates = SOURCE_MIX[s["pcode"]]
        exposures = allocate(s["exposure"], weights)
        ideal_entries = [x * r / 100 for x, r in zip(exposures, rates)]
        entries = allocate(s["entries"], ideal_entries)
    rows = []
    for name, ex, en in zip(SOURCE_NAMES, exposures, entries):
        rows.append({"source": name, "exposure": ex, "entries": en, "rate": en / ex * 100,
                     "exposure_share": ex / s["exposure"] * 100, "entry_share": en / s["entries"] * 100})
    assert sum(x["exposure"] for x in rows) == s["exposure"]
    assert sum(x["entries"] for x in rows) == s["entries"]
    return rows


def build_cohorts(s):
    dens = allocate(s["ret_den"], COHORT_WEIGHTS)
    ideals = [d * s["retention_rate"] / 100 * m for d, m in zip(dens, COHORT_MULT)]
    nums = allocate(s["ret_num"], ideals)
    rows = []
    for i, (window, den, num) in enumerate(zip(COHORT_WINDOWS, dens, nums), 1):
        assert num <= den
        rows.append({"cohort": f"C{i}", "window": window, "eligible": den, "retained": num,
                     "rate": num / den * 100})
    assert sum(x["eligible"] for x in rows) == s["ret_den"]
    assert sum(x["retained"] for x in rows) == s["ret_num"]
    return rows


for s in SESSIONS:
    s["sources"] = build_sources(s)
    s["cohorts"] = build_cohorts(s)


def write_sheet(ws, title, headers, rows, widths, notes=None):
    ncol = len(headers)
    write_title(ws, title, ncol)
    r = 2
    for note in notes or []:
        ws.cell(row=r, column=1, value=note)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
        r += 1
    r += 1
    hdr = r
    for c, h in enumerate(headers, 1):
        ws.cell(row=hdr, column=c, value=h)
    style_header(ws, hdr, ncol)
    for row in rows:
        r += 1
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=hdr + 1)
    ws.freeze_panes = ws.cell(row=hdr + 1, column=1)


def save_wb(wb, path):
    wb.save(path)
    print("wrote", os.path.relpath(path, ROOT))


# ---------- 附件01：日播场次流量汇总 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "场次流量汇总"
headers = ["场次编号", "日期", "星期", "平台", "开播-下播", "时长(min)", "场次类型", "主题", "曝光UV", "进房UV", "进房率(%)", "平均在线", "峰值在线", "峰值时点", "峰值位置(%)", "末30min均值", "末30min/峰值(%)", "可评估进场人数", "5min留存人数", "5min留存率(%)", "曲线采样点数"]
rows = []
for s in SESSIONS:
    rows.append([s["sid"], s["date"], s["weekday"], s["platform"], f'{s["start"]}-{s["end"]}', DURATION_MIN, s["stype"], s["theme"], s["exposure"], s["entries"], round(s["entry_rate"], 2), int(s["avg_online"]), s["peak"], s["peak_time"], round(s["peak_pos"], 1), round(s["end30_avg"], 1), round(s["end30_ratio"], 1), s["ret_den"], s["ret_num"], round(s["retention_rate"], 2), SAMPLES])
write_sheet(ws, "棉朵BloomBaby · 日播场次流量汇总（2025-10-20~2025-10-22）", headers, rows,
            [24, 12, 8, 8, 14, 10, 11, 24, 11, 10, 10, 10, 10, 10, 12, 12, 14, 14, 13, 13, 12],
            ["口径：进房率=进房UV÷曝光UV；平均在线=附件02同一16个10分钟采样点算术均值；峰值位置=峰值采样点距开播分钟÷150分钟；末30min均值按LT-005固定取最后3个采样点均值；5分钟留存率=留存人数÷可评估进场人数。"])
ws = wb.create_sheet("指标口径")
write_sheet(ws, "附件01指标口径与一致性声明", ["口径项", "定义", "权威来源"], [
    ["曝光UV", "直播回放/feed/搜索等入口触达人数，平台去重口径", "附件01汇总+附件04分来源明细"],
    ["进房UV", "点击进入直播间人数；进房率=进房UV÷曝光UV×100%", "附件01汇总+附件04分来源明细"],
    ["平均在线", "16个10分钟采样点在线人数算术均值", "附件02逐点曲线"],
    ["5分钟留存率", "进入直播间且可观察满5分钟的人群中，5分钟后仍在线人数占比", "附件04留存cohort明细"],
    ["一致性", "附件01平均在线/峰值必须能由附件02重算；进房与留存分子分母必须能由附件04重算", "附件01/02/04交叉校验"],
], [18, 72, 42])
save_wb(wb, os.path.join(ATT, "附件01_日播场次流量汇总.xlsx"))

# ---------- 附件02：在线人数曲线明细 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "在线曲线"
headers = ["场次编号", "日期", "平台", "时间点", "距开播分钟", "在线人数", "环比上点(%)", "曲线标记"]
rows = []
for s in SESSIONS:
    event_low_times = set()
    recovery_times = set()
    for ev in s["events"]:
        event_low_times.update(t for t, _ in ev["low_points"])
        if ev["recovery_idx"] is not None:
            recovery_times.add(s["times"][ev["recovery_idx"]])
    for i, (t, val) in enumerate(zip(s["times"], s["curve"])):
        pct = None if i == 0 else round((val - s["curve"][i - 1]) / s["curve"][i - 1] * 100, 1)
        marks = []
        if i == s["peak_idx"]:
            marks.append("峰值")
        if t in event_low_times:
            marks.append("中断低位")
        if t in recovery_times:
            marks.append("中断恢复")
        if s["shape"] == "near" and i == s["max_drop"]["idx"]:
            marks.append("瞬时回落未达中断阈值")
        rows.append([s["sid"], s["date"], s["platform"], t, i * 10, val, pct, "；".join(marks)])
write_sheet(ws, "棉朵BloomBaby · 日播在线人数10分钟采样曲线（9场共144点）", headers, rows,
            [24, 12, 8, 9, 11, 10, 12, 28],
            ["采样间隔10分钟；时间点为该时刻在线并发人数。环比上点=(当点-上一采样点)÷上一采样点×100%，首点留空。LT-004中断须同时满足单点跌幅≥40%且低位连续≥2个采样点。"])
ws = wb.create_sheet("采样口径")
write_sheet(ws, "附件02采样口径", ["项目", "说明"], [
    ["采样点数", "每场16点，覆盖开播至下播150分钟；9场共144点"],
    ["末30分钟", "按LT-005固定取最后3个采样点均值，作为下播前30分钟形态指标"],
    ["中断检测", "单点跌幅≥40%，且当前点与下一点均≤下跌前值的60%；恢复点为重新高于60%阈值的采样点"],
    ["排除项", "跌幅低于40%的瞬时回落不得判为LT-004流量中断"],
], [18, 90])
save_wb(wb, os.path.join(ATT, "附件02_在线人数曲线明细.xlsx"))

# ---------- 附件03：场次类型目标与预警规则 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "场次类型目标"
headers = ["场次类型", "适用平台与时段", "平均在线目标", "进房率目标(%)", "5分钟留存目标(%)", "说明"]
rows = [[k, f'{v["platform"]} 19:00起晚场日播', v["online"], v["entry"], v["retention"], v["desc"]] for k, v in TARGETS.items()]
write_sheet(ws, "场次类型与在线流量目标（LT-001）", headers, rows, [12, 26, 14, 14, 16, 34])
ws = wb.create_sheet("预警与判定规则")
rules = [
    ["LT-001", "场次类型分级", "按平台与日播时段匹配DY-EVE/TM-EVE/KS-EVE目标；不得跨平台套用目标。"],
    ["LT-002", "三指标预警档", "在线人数达成率、进房率达成率、留存达成率分别=实际÷目标×100%；≥100%达标，80%~<100%黄色，<80%红色；综合预警取三指标最差档。"],
    ["LT-003", "指标口径", "在线人数指标使用平均在线；进房率=进房UV÷曝光UV；留存指标使用5分钟留存率。峰值在线只用于曲线形态，不替代在线人数指标。"],
    ["LT-004", "流量中断事件检测", "在线人数单点跌幅≥40%，且当前点与下一连续采样点均≤下跌前值60%，判1起流量中断事件；恢复点单独记录。该判定与目标预警相互独立。"],
    ["LT-005", "曲线形态分析", "峰值位置在开播后30%~70%为正常；末30分钟在线均值÷峰值≥35%为收播正常；需标注中峰、前场峰值、后场峰值、中断恢复、瞬时回落等形态。"],
    ["LT-006", "处置建议输出", "红色场当日上报直播负责人并联动投放/平台排查；黄色场纳入次日复盘；中断事件转异常事件登记并附曲线与日志证据；边界达标场列入观察。"],
    ["LT-007", "复算一致性", "附件01平均在线和峰值必须能由附件02曲线重算；附件01进房/留存分子分母必须能由附件04合计重算；报告须注明四舍五入口径。"],
]
write_sheet(ws, "在线流量目标与预警规则（LT-001~007）", ["规则编号", "规则名称", "判定口径"], rules, [10, 22, 100])
ws = wb.create_sheet("输出要求")
write_sheet(ws, "日播在线流量监控报告输出要求", ["模块", "必填内容"], [
    ["场次指标达成", "9场三指标实际值、目标、达成率、单项档位、综合预警"],
    ["红黄预警清单", "红色/黄色场次、触发指标、边界达标关注项"],
    ["中断事件检测", "LT-004事件、排除项、关键采样点与证据日志"],
    ["曲线形态分析", "峰值位置、末30分钟/峰值、逐场形态标签"],
    ["处置建议", "按场次落到投放、推流、主播话术或次日观察动作"],
], [20, 86])
save_wb(wb, os.path.join(ATT, "附件03_场次类型目标与预警规则.xlsx"))

# ---------- 附件04：进房留存明细 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "分来源进房漏斗"
headers = ["场次编号", "日期", "平台", "流量来源", "曝光UV", "进房UV", "来源进房率(%)", "曝光占比(%)", "进房占比(%)", "备注"]
rows = []
for s in SESSIONS:
    for src in s["sources"]:
        note = ""
        if s["sid"] == "LIVE-DY-20251022-01" and src["source"] == "付费feed":
            note = "实际曝光61,200，低于投放计划90,000；素材CTR偏低"
        rows.append([s["sid"], s["date"], s["platform"], src["source"], src["exposure"], src["entries"], round(src["rate"], 2), round(src["exposure_share"], 1), round(src["entry_share"], 1), note])
write_sheet(ws, "分来源进房漏斗明细（各来源合计=附件01场次曝光/进房）", headers, rows,
            [24, 12, 8, 12, 11, 10, 14, 12, 12, 44],
            ["来源进房率=该来源进房UV÷该来源曝光UV。分来源曝光和进房分别加总必须等于附件01场次曝光UV与进房UV。"])
ws = wb.create_sheet("留存cohort明细")
headers = ["场次编号", "日期", "平台", "cohort", "进场窗口", "可评估进场人数", "5min留存人数", "5min留存率(%)", "备注"]
rows = []
for s in SESSIONS:
    for c in s["cohorts"]:
        note = ""
        if s["sid"] == "LIVE-TM-20251021-01":
            note = "整场留存低于目标，需复盘前5分钟讲解节奏"
        if s["sid"] == "LIVE-KS-20251020-01":
            note = "中断恢复后召回不足，整场留存达成87.0%"
        rows.append([s["sid"], s["date"], s["platform"], c["cohort"], c["window"], c["eligible"], c["retained"], round(c["rate"], 1), note])
write_sheet(ws, "5分钟留存cohort明细（各cohort合计=附件01留存分子分母）", headers, rows,
            [24, 12, 8, 8, 18, 15, 14, 14, 42],
            ["可评估进场人数=开播后进入且有完整5分钟观察窗的观众；5分钟留存率=5min留存人数÷可评估进场人数。末段进场人数受观察窗限制不计入。"])
ws = wb.create_sheet("场次合计校验")
rows = []
for s in SESSIONS:
    rows.append([s["sid"], s["platform"], sum(x["exposure"] for x in s["sources"]), s["exposure"], sum(x["entries"] for x in s["sources"]), s["entries"], sum(x["eligible"] for x in s["cohorts"]), s["ret_den"], sum(x["retained"] for x in s["cohorts"]), s["ret_num"], "一致"])
write_sheet(ws, "附件04与附件01分子分母合计校验", ["场次编号", "平台", "来源曝光合计", "附件01曝光", "来源进房合计", "附件01进房", "cohort分母合计", "附件01分母", "cohort分子合计", "附件01分子", "校验"], rows, [24, 8, 14, 12, 14, 12, 14, 12, 14, 12, 8])
save_wb(wb, os.path.join(ATT, "附件04_进房留存明细.xlsx"))

# ---------- 附件05：直播操作与事件日志 ----------
def standard_logs(s):
    st = parse_hm(s["start"])
    return [
        [s["date"], s["sid"], s["platform"], s["start"], "开播检查", "推流、商品链接、福利库存与投放计划开播前检查完成", f'OP-{s["sid"]}-01', "场控"],
        [s["date"], s["sid"], s["platform"], hm(st + timedelta(minutes=25)), "第一轮主推", f'围绕「{s["theme"]}」完成第一轮利益点讲解与互动提问', f'OP-{s["sid"]}-02', "主播运营"],
        [s["date"], s["sid"], s["platform"], hm(st + timedelta(minutes=75)), "中场节奏", "执行中场福利/抽奖/秒杀口播，观察在线曲线与评论反馈", f'OP-{s["sid"]}-03', "场控"],
        [s["date"], s["sid"], s["platform"], hm(st + timedelta(minutes=140)), "收尾动作", "下播前10分钟执行收尾转化与次日预约口播", f'OP-{s["sid"]}-04', "主播运营"],
    ]


SPECIAL_LOGS = {
    "LIVE-KS-20251020-01": [
        ["2025-10-20", "LIVE-KS-20251020-01", "快手", "20:27", "推流告警", "推流码率骤降并触发平台告警，场控启动备用链路检查", "KS-LOG-20251020-03", "技术场控"],
        ["2025-10-20", "LIVE-KS-20251020-01", "快手", "20:31", "应急处置", "切换备用网络并重启编码器，主播以福利口播留人", "KS-LOG-20251020-04", "技术场控"],
        ["2025-10-20", "LIVE-KS-20251020-01", "快手", "20:44", "推流恢复", "推流指标恢复稳定；20:50采样点在线回升至1,069", "KS-LOG-20251020-05", "技术场控"],
    ],
    "LIVE-DY-20251022-01": [
        ["2025-10-22", "LIVE-DY-20251022-01", "抖音", "18:50", "投放计划核对", "付费feed计划曝光90,000；实际曝光以附件04付费feed 61,200为准", "DY-LOG-20251022-01", "投放负责人"],
        ["2025-10-22", "LIVE-DY-20251022-01", "抖音", "20:35", "素材预警", "feed素材CTR低于日播基准，进房成本抬升，未形成有效补量", "DY-LOG-20251022-02", "投放负责人"],
        ["2025-10-22", "LIVE-DY-20251022-01", "抖音", "21:00", "瞬时回落", "在线由20:50的3,226回落至2,134，跌幅33.8%，未达LT-004阈值", "DY-LOG-20251022-03", "场控"],
    ],
    "LIVE-TM-20251021-01": [
        ["2025-10-21", "LIVE-TM-20251021-01", "天猫", "20:05", "开场讲解", "辅食机福利利益点前置不足，新进观众前5分钟互动偏弱", "TM-LOG-20251021-01", "主播运营"],
        ["2025-10-21", "LIVE-TM-20251021-01", "天猫", "20:25", "节奏观察", "冲泡演示连续讲解时长偏长，评论提问集中于价格与清洗步骤", "TM-LOG-20251021-02", "主播运营"],
    ],
}

log_rows = []
for s in SESSIONS:
    log_rows.extend(standard_logs(s))
    log_rows.extend(SPECIAL_LOGS.get(s["sid"], []))
log_rows.sort(key=lambda r: (r[0], r[1], r[3]))

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "操作事件日志"
write_sheet(ws, "直播操作与事件日志（含投放、排品、推流证据）", ["日期", "场次编号", "平台", "时间", "事件类型", "事件描述", "证据编号", "责任角色"], log_rows,
            [12, 24, 8, 9, 13, 70, 22, 12],
            ["该日志用于解释流量异常，不改变LT-004曲线判定。证据编号对应场控截图、平台告警或投放后台导出记录。"])
ws = wb.create_sheet("投放计划核对")
factor = {
    "LIVE-DY-20251020-01": 1.04, "LIVE-TM-20251020-01": 1.02, "LIVE-KS-20251020-01": 0.98,
    "LIVE-DY-20251021-01": 1.00, "LIVE-TM-20251021-01": 0.99, "LIVE-KS-20251021-01": 1.01,
    "LIVE-DY-20251022-01": 0.68, "LIVE-TM-20251022-01": 1.05, "LIVE-KS-20251022-01": 1.03,
}
media_rows = []
for s in SESSIONS:
    paid = next(x for x in s["sources"] if x["source"] == "付费feed")
    if s["sid"] == "LIVE-DY-20251022-01":
        planned = 90000
    else:
        planned = int(round(paid["exposure"] / factor[s["sid"]], -2))
    media_rows.append([s["sid"], s["date"], s["platform"], "付费feed", planned, paid["exposure"], round(paid["exposure"] / planned * 100, 1), paid["entries"], round(paid["rate"], 2), "计划不足+CTR偏低" if s["sid"] == "LIVE-DY-20251022-01" else "正常波动"])
write_sheet(ws, "付费feed投放计划与实际核对", ["场次编号", "日期", "平台", "流量来源", "计划曝光", "实际曝光", "交付率(%)", "实际进房UV", "来源进房率(%)", "备注"], media_rows,
            [24, 12, 8, 12, 11, 11, 10, 13, 14, 24],
            ["实际曝光/进房来自附件04分来源进房漏斗。LIVE-DY-20251022-01计划曝光90,000、实际曝光61,200，交付率68.0%。"])
ws = wb.create_sheet("证据索引")
evidence_rows = []
for r in log_rows:
    evidence_rows.append([r[6], r[1], r[4], r[3], r[5], "场控截图/平台告警/投放后台导出", r[7]])
write_sheet(ws, "证据索引", ["证据编号", "场次编号", "事件类型", "时间", "证据内容摘要", "证据形式", "责任角色"], evidence_rows,
            [22, 24, 13, 9, 64, 28, 12])
save_wb(wb, os.path.join(ATT, "附件05_直播操作与事件日志.xlsx"))

# ---------- 交付物 ----------
warning_counts = {"达标": 0, "黄色": 0, "红色": 0}
for s in SESSIONS:
    warning_counts[s["overall"]] += 1
red_sessions = [s for s in SESSIONS if s["overall"] == "红色"]
yellow_sessions = [s for s in SESSIONS if s["overall"] == "黄色"]
boundary_sessions = [s for s in SESSIONS if abs(s["rates"]["entry"] - 100.0) < 0.05 and s["overall"] == "达标"]
all_events = [(s, ev) for s in SESSIONS for ev in s["events"]]
peak_pos_values = [s["peak_pos"] for s in SESSIONS]
end30_values = [s["end30_ratio"] for s in SESSIONS]

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "结论摘要"
summary_rows = [
    ["监控范围", f'{WINDOW} 三平台日播9场；每场16个10分钟采样点，共{len(SESSIONS) * SAMPLES}点'],
    ["综合预警分布", f'达标{warning_counts["达标"]}场、黄色预警{warning_counts["黄色"]}场、红色预警{warning_counts["红色"]}场'],
    ["红色预警", "LIVE-DY-20251022-01：在线95.0%/进房75.0%/留存95.0%，进房率触发红色"],
    ["黄色预警", "LIVE-KS-20251020-01（留存87.0%）与LIVE-TM-20251021-01（在线96.0%/留存80.0%）"],
    ["流量中断", "1起：LIVE-KS-20251020-01 20:20→20:30由1,267跌至376，20:30/20:40连续低位"],
    ["未达阈值回落", "LIVE-DY-20251022-01 20:50→21:00跌幅33.8%，不构成LT-004中断"],
    ["曲线形态", f'峰值位置{min(peak_pos_values):.1f}%~{max(peak_pos_values):.1f}%；末30min/峰值{min(end30_values):.1f}%~{max(end30_values):.1f}%，均在正常范围'],
]
write_sheet(ws, "棉朵BloomBaby日播在线流量监控报告 · 结论摘要", ["项目", "结论"], summary_rows, [18, 100])

ws = wb.create_sheet("场次指标达成")
headers = ["场次编号", "日期", "平台", "场次类型", "平均在线", "在线目标", "在线达成率%", "在线档位", "实际进房率%", "进房目标%", "进房达成率%", "进房档位", "5min留存率%", "留存目标%", "留存达成率%", "留存档位", "综合预警", "峰值在线", "峰值时点"]
rows = []
for s in SESSIONS:
    t = TARGETS[s["stype"]]
    rows.append([s["sid"], s["date"], s["platform"], s["stype"], int(s["avg_online"]), t["online"], round(s["rates"]["online"], 1), s["metric_levels"]["online"], round(s["entry_rate"], 2), t["entry"], round(s["rates"]["entry"], 1), s["metric_levels"]["entry"], round(s["retention_rate"], 2), t["retention"], round(s["rates"]["retention"], 1), s["metric_levels"]["retention"], s["overall"], s["peak"], s["peak_time"]])
write_sheet(ws, "9场三指标达成与综合预警（达成率=实际÷目标×100%）", headers, rows,
            [24, 12, 8, 11, 10, 10, 12, 10, 12, 11, 12, 10, 13, 11, 12, 10, 10, 10, 10])

ws = wb.create_sheet("红黄预警清单")
warn_rows = []
for s in red_sessions:
    warn_rows.append(["红色预警", s["sid"], s["platform"], "进房率", f'进房率{s["entry_rate"]:.2f}%÷目标{TARGETS[s["stype"]]["entry"]:.1f}%={s["rates"]["entry"]:.1f}%', "当日上报直播负责人与投放负责人，复盘feed交付、素材CTR和人群定向", "DY-LOG-20251022-01"])
for s in yellow_sessions:
    if s["sid"] == "LIVE-KS-20251020-01":
        key = f'留存率{s["retention_rate"]:.2f}%÷目标45.0%={s["rates"]["retention"]:.1f}%'
        action = "复盘中断恢复后的召回节奏与推流备用链路"
        ev = "KS-LOG-20251020-03"
    else:
        key = f'在线{s["rates"]["online"]:.1f}%+留存{s["rates"]["retention"]:.1f}%（80.0%为黄色边界）'
        action = "优化开播前5分钟利益点前置与演示分段"
        ev = "TM-LOG-20251021-01"
    warn_rows.append(["黄色预警", s["sid"], s["platform"], "最差指标", key, action, ev])
for s in boundary_sessions:
    warn_rows.append(["达标边界关注", s["sid"], s["platform"], "进房率", f'进房达成率恰为{s["rates"]["entry"]:.1f}%', "不判预警，列次日观察", "附件01/04复核"])
write_sheet(ws, "红色/黄色预警与达标边界关注清单", ["类型", "场次编号", "平台", "触发项", "关键数值", "处置建议", "证据"], warn_rows,
            [14, 24, 8, 11, 54, 58, 22])

ws = wb.create_sheet("中断事件检测")
det_rows = []
for s in SESSIONS:
    if s["events"]:
        for ev in s["events"]:
            det_rows.append([s["sid"], s["platform"], "是", f'{ev["from_time"]}→{ev["time"]}', ev["from"], ev["to"], round(ev["drop_pct"], 1), "；".join(f'{t}:{v}' for t, v in ev["low_points"]), s["times"][ev["recovery_idx"]] if ev["recovery_idx"] is not None else "未恢复", "跌幅≥40%且连续2点≤前值60%", "KS-LOG-20251020-03"])
    else:
        det_rows.append([s["sid"], s["platform"], "否", f'{s["max_drop"]["from_time"]}→{s["max_drop"]["time"]}', s["max_drop"]["from"], s["max_drop"]["to"], round(s["max_drop"]["drop_pct"], 1), "不适用", "不适用", "最大相邻跌幅<40%" if s["max_drop"]["drop_pct"] < 40 else "未满足连续低位", "曲线复核"])
write_sheet(ws, "LT-004流量中断事件检测与排除项", ["场次编号", "平台", "是否中断", "最大下跌区间", "下跌前", "下跌后", "跌幅%", "连续低位点", "恢复点", "判定依据", "证据"], det_rows,
            [24, 8, 10, 16, 10, 10, 9, 24, 10, 34, 22])

ws = wb.create_sheet("曲线形态分析")
shape_rows = []
for s in SESSIONS:
    base_verdict = "峰值/收播正常" if 30 <= s["peak_pos"] <= 70 and s["end30_ratio"] >= 35 else "峰值/收播异常"
    if s["events"]:
        verdict = base_verdict + "；有LT-004中断"
    elif s["max_drop"]["drop_pct"] >= 25:
        verdict = base_verdict + "；瞬时回落未中断"
    else:
        verdict = base_verdict
    shape_rows.append([s["sid"], s["platform"], s["shape_label"], s["peak"], s["peak_time"], round(s["peak_pos"], 1), round(s["end30_avg"], 1), round(s["end30_ratio"], 1), verdict, f'最大相邻跌幅{s["max_drop"]["drop_pct"]:.1f}%'])
write_sheet(ws, "逐场曲线形态分析", ["场次编号", "平台", "形态标签", "峰值在线", "峰值时点", "峰值位置%", "末30min均值", "末30min/峰值%", "形态判定", "最大相邻跌幅"], shape_rows,
            [24, 8, 20, 10, 10, 11, 13, 15, 10, 15])

ws = wb.create_sheet("处置建议")
action_rows = [
    ["LIVE-DY-20251022-01", "红色预警", "投放负责人+直播负责人", "当日复盘付费feed计划90,000与实际61,200的交付缺口；拆解素材CTR、人群定向和预算消耗；次日开播前重置素材并保留自然推荐对照", "DY-LOG-20251022-01/02"],
    ["LIVE-KS-20251020-01", "黄色预警+中断事件", "技术场控+主播运营", "转异常事件登记；核查推流网络、编码器与备用链路；复盘20:44恢复后的福袋/口播召回节奏", "KS-LOG-20251020-03/04/05"],
    ["LIVE-TM-20251021-01", "黄色预警", "主播运营", "优化开播前5分钟利益点前置、冲泡演示分段与评论区问题回收，重点提升新进场观众5分钟留存", "TM-LOG-20251021-01/02"],
    ["LIVE-DY-20251021-01；LIVE-KS-20251021-01", "达标边界关注", "场控", "进房达成率恰为100.0%，次日继续观察分来源进房波动，不升级为预警", "附件01/04"],
    ["其余达标场", "达标", "直播运营", "沉淀中峰/前场峰值/后场峰值节奏与排品模板，复用有效福利口播时点", "附件02曲线"],
]
write_sheet(ws, "分场次处置建议", ["对象", "触发类型", "责任角色", "动作", "证据"], action_rows, [34, 18, 20, 88, 28])

ws = wb.create_sheet("口径与复算")
check_rows = []
for s in SESSIONS:
    curve_ok = abs(sum(s["curve"]) / SAMPLES - s["avg_online"]) < 1e-9 and max(s["curve"]) == s["peak"]
    source_ok = sum(x["exposure"] for x in s["sources"]) == s["exposure"] and sum(x["entries"] for x in s["sources"]) == s["entries"]
    cohort_ok = sum(x["eligible"] for x in s["cohorts"]) == s["ret_den"] and sum(x["retained"] for x in s["cohorts"]) == s["ret_num"]
    check_rows.append([s["sid"], "通过" if curve_ok else "失败", "通过" if source_ok else "失败", "通过" if cohort_ok else "失败", f'在线{int(s["avg_online"])}÷{TARGETS[s["stype"]]["online"]}；进房{s["entry_rate"]:.2f}%÷{TARGETS[s["stype"]]["entry"]:.1f}%；留存{s["retention_rate"]:.2f}%÷{TARGETS[s["stype"]]["retention"]:.1f}%'])
write_sheet(ws, "口径与复算校验", ["场次编号", "曲线校验", "来源漏斗校验", "留存cohort校验", "达成率复算式"], check_rows, [24, 10, 14, 15, 82],
            ["预警口径：达成率≥100%达标，80%~<100%黄色，<80%红色；综合预警取三指标最差档。百分比展示保留1位或2位小数。"])
save_wb(wb, os.path.join(DEL, "棉朵BloomBaby日播在线流量监控报告.xlsx"))

# ---------- stats.json ----------
near_session = SESSION_BY_ID["LIVE-DY-20251022-01"]
near_drop = near_session["max_drop"]
near_media = next(r for r in media_rows if r[0] == near_session["sid"])
consistency = {
    "curve_avg_peak_match": all(abs(sum(s["curve"]) / SAMPLES - s["avg_online"]) < 1e-9 and max(s["curve"]) == s["peak"] for s in SESSIONS),
    "source_exposure_entries_match": all(sum(x["exposure"] for x in s["sources"]) == s["exposure"] and sum(x["entries"] for x in s["sources"]) == s["entries"] for s in SESSIONS),
    "cohort_retention_match": all(sum(x["eligible"] for x in s["cohorts"]) == s["ret_den"] and sum(x["retained"] for x in s["cohorts"]) == s["ret_num"] for s in SESSIONS),
    "expected_sample_points": len(SESSIONS) * SAMPLES == 144,
}
assert all(consistency.values()), consistency

stats = {
    "tid": TID,
    "skill": "监控直播在线流量",
    "scenario": "棉朵BloomBaby三平台日播在线流量监控",
    "window": WINDOW,
    "report_date": REPORT_DATE,
    "session_count": len(SESSIONS),
    "sample_points": len(SESSIONS) * SAMPLES,
    "targets": TARGETS,
    "warning_distribution": warning_counts,
    "results": [
        {
            "sid": s["sid"], "date": s["date"], "platform": s["platform"], "stype": s["stype"],
            "avg_online": s["avg_online"], "entry_rate": round(s["entry_rate"], 2), "retention_rate": round(s["retention_rate"], 2),
            "online_attainment": round(s["rates"]["online"], 1), "entry_attainment": round(s["rates"]["entry"], 1), "retention_attainment": round(s["rates"]["retention"], 1),
            "metric_levels": s["metric_levels"], "overall": s["overall"],
            "peak": s["peak"], "peak_time": s["peak_time"], "peak_pos": round(s["peak_pos"], 1),
            "end30_ratio": round(s["end30_ratio"], 1), "shape_label": s["shape_label"],
            "max_drop_pct": round(s["max_drop"]["drop_pct"], 1), "interruption_count": len(s["events"]),
        }
        for s in SESSIONS
    ],
    "red_sessions": [s["sid"] for s in red_sessions],
    "yellow_sessions": [s["sid"] for s in yellow_sessions],
    "boundary_watch": [s["sid"] for s in boundary_sessions],
    "interruption_events": [
        {
            "sid": s["sid"], "drop": f'{ev["from_time"]}→{ev["time"]}', "from": ev["from"], "to": ev["to"],
            "drop_pct": round(ev["drop_pct"], 1), "low_points": ev["low_points"],
            "recovery_time": s["times"][ev["recovery_idx"]] if ev["recovery_idx"] is not None else None,
            "evidence": "KS-LOG-20251020-03",
        }
        for s, ev in all_events
    ],
    "near_miss": {
        "sid": near_session["sid"], "drop": f'{near_drop["from_time"]}→{near_drop["time"]}',
        "from": near_drop["from"], "to": near_drop["to"], "drop_pct": round(near_drop["drop_pct"], 1),
        "decision": "不构成LT-004流量中断",
    },
    "curve_shape_summary": {
        "peak_pos_min": round(min(peak_pos_values), 1), "peak_pos_max": round(max(peak_pos_values), 1),
        "end30_ratio_min": round(min(end30_values), 1), "end30_ratio_max": round(max(end30_values), 1),
    },
    "paid_feed_key_fact": {"sid": near_session["sid"], "planned_exposure": near_media[4], "actual_exposure": near_media[5], "delivery_rate": near_media[6]},
    "consistency_checks": consistency,
    "files": {
        "attachments": [
            "附件01_日播场次流量汇总.xlsx", "附件02_在线人数曲线明细.xlsx", "附件03_场次类型目标与预警规则.xlsx", "附件04_进房留存明细.xlsx", "附件05_直播操作与事件日志.xlsx",
        ],
        "deliverables": ["棉朵BloomBaby日播在线流量监控报告.xlsx"],
    },
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print("wrote", os.path.relpath(os.path.join(TMP, "stats.json"), ROOT))
print("summary", json.dumps({"sessions": len(SESSIONS), "samples": len(SESSIONS) * SAMPLES, "warnings": warning_counts, "interruptions": len(all_events)}, ensure_ascii=False))
