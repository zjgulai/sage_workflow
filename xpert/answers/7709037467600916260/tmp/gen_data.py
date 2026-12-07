#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037467600916260 商家风险治理工作流 > 计算商家风险等级（P1，meta_hit=true）
场景：棉朵BloomBaby 平台治理组 2026 年 3 月月度例行商家风险等级测算。
      常态化月算 + 与 2 月等级对照 + 环比变动归因 + 恰压线/跨档跃迁/连续三月趋势边界判例。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json。
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, style_header, wrap_all, write_title  # noqa: E402

TID = "7709037467600916260"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
RUN_DATE = date(2026, 4, 5)
WINDOW_END = date(2026, 3, 31)
WINDOW_START = date(2026, 1, 1)
N_MERCHANTS = 42

# ============================================================
# 一、商家合成输入与维度设计参数
# 注意：本区只用于生成附件中的原始事实行；所有总分、等级、分布、归因均由下方函数实算。
# 当前四维顺序：V违规事件分、T交易质量分、S履约服务分、C合规资质分。
# ============================================================
CUR_COMP_ROWS = [
    (8.4, 11.8, 7.2, 5), (12.4, 18.36, 10.5, 5), (16.8, 22.88, 14.3, 10),
    (27.6, 62.0, 30.3, 20), (11.2, 39.84, 16.3, 10), (28.0, 15.6, 17.0, 10),
    (10.8, 38.8, 15.9, 10), (14.4, 22.44, 12.4, 5), (34.8, 50.84, 29.6, 15),
    (18.8, 26.64, 16.1, 10), (30.4, 20.4, 19.2, 10), (30.4, 67.2, 32.7, 20),
    (19.2, 27.68, 16.5, 10), (48.0, 44.0, 34.0, 20), (45.6, 64.12, 38.9, 25),
    (52.8, 75.16, 44.7, 25), (57.6, 80.4, 48.8, 30), (52.4, 51.2, 37.7, 20),
    (8.0, 34.64, 13.7, 10), (34.0, 49.16, 28.8, 15), (39.2, 55.44, 33.3, 20),
    (55.6, 54.04, 40.5, 25), (38.4, 54.4, 32.7, 20), (29.6, 66.16, 32.1, 20),
    (19.2, 26.72, 16.2, 10), (10.8, 38.8, 15.9, 10), (68.0, 72.4, 51.0, 30),
    (71.6, 78.96, 54.1, 30), (39.2, 54.8, 33.1, 20), (90.0, 53.2, 75.0, 50),
    (27.2, 62.0, 30.1, 20), (84.4, 94.96, 65.0, 40), (58.8, 83.44, 50.1, 30),
    (36.8, 51.28, 31.3, 20), (12.0, 40.56, 16.8, 10), (95.2, 70.68, 80.0, 55),
    (29.2, 41.88, 25.0, 15), (19.6, 27.68, 16.7, 10), (21.2, 31.12, 18.2, 10),
    (39.6, 56.8, 33.8, 20), (31.6, 68.88, 33.7, 20), (17.2, 23.6, 14.6, 10),
]
PREV_COMP_ROWS = [
    (9.2, 12.52, 7.7, 5), (17.6, 24.24, 15.0, 10), (14.8, 22.76, 12.7, 5),
    (54.8, 52.68, 39.8, 25), (29.2, 18.0, 18.1, 10), (11.2, 40.48, 16.5, 10),
    (30.4, 19.76, 19.0, 10), (13.6, 21.08, 11.7, 5), (26.4, 36.44, 22.4, 15),
    (19.6, 27.36, 16.6, 10), (10.8, 38.8, 15.9, 10), (49.2, 46.08, 35.0, 20),
    (18.0, 25.6, 15.5, 10), (31.2, 68.24, 33.3, 20), (44.8, 64.4, 37.9, 20),
    (58.8, 82.8, 49.9, 30), (55.2, 76.64, 46.8, 30), (10.8, 38.48, 15.8, 10),
    (28.8, 16.96, 17.7, 10), (32.8, 46.76, 27.7, 15), (39.6, 56.8, 33.8, 20),
    (30.4, 66.16, 32.5, 20), (35.2, 47.84, 29.8, 20), (50.0, 47.76, 35.8, 20),
    (19.6, 28.08, 16.7, 10), (32.4, 23.52, 20.8, 10), (50.8, 95.92, 50.0, 30),
    (28.4, 63.44, 30.9, 20), (38.4, 53.36, 32.5, 20), (65.2, 91.48, 55.5, 35),
    (51.6, 50.56, 37.1, 20), (51.6, 97.68, 50.7, 30), (49.6, 69.96, 42.1, 25),
    (34.4, 50.2, 29.2, 15), (28.4, 16.32, 17.3, 10), (88.0, 87.2, 70.0, 50),
    (27.6, 38.12, 23.4, 15), (18.8, 26.64, 16.1, 10), (23.2, 33.2, 19.6, 10),
    (39.2, 56.08, 33.5, 20), (49.6, 46.72, 35.4, 20), (16.0, 20.88, 13.4, 10),
]
assert len(CUR_COMP_ROWS) == len(PREV_COMP_ROWS) == N_MERCHANTS

SHOP_NAMES = [
    "柔初旗舰店", "星襁褓母婴店", "安睡堡旗舰店", "小鹿抚育店", "初乳坊用品店", "云棉宝贝店",
    "恬然婴品店", "蓝围裙育儿店", "萌芽拾光店", "松果亲子店", "棉布屋甄选店", "小耳朵家居店",
    "牛奶瓶喂育店", "晨光爬行垫店", "贝乐乐玩具店", "咿呀学语店", "浴巾小岛店", "月牙寝居店",
    "嘟嘟出行用品店", "星河纸尿裤店", "棉柔严选店", "清水洗护店", "小木马玩具店", "安心哺喂店",
    "柔云服饰店", "森呼吸婴品店", "彩虹围嘴店", "积木森林店", "暖冬被服店", "启初玩具店",
    "海豚洗浴用品店", "轻舟母婴店", "豆豆寝具店", "小鹿洗护店", "乖乖哺喂店", "棉花堂亲子店",
    "糯米团服饰店", "云朵摇篮店", "橙子树婴品店", "风铃草母婴店", "青苔小屋店", "初阳亲子店",
]
assert len(SHOP_NAMES) == N_MERCHANTS
CATEGORIES = ["纸尿裤", "婴童服饰", "喂养用品", "洗护用品", "玩具早教", "寝居用品"]
CHANNELS = ["天猫", "京东", "抖音", "自营APP"]

# ============================================================
# 二、评分规则函数（附件05的口径在代码中等价实现）
# ============================================================
def grade_of(score):
    if score >= 80:
        return "E"
    if score >= 60:
        return "D"
    if score >= 40:
        return "C"
    if score >= 20:
        return "B"
    return "A"


GRADE_NAME = {"A": "低风险", "B": "常规", "C": "关注", "D": "高风险", "E": "重大风险"}
GRADE_ORDER = {g: i for i, g in enumerate("ABCDE")}


def total_of(v, t, s, c):
    return round(0.40 * v + 0.25 * t + 0.20 * s + 0.15 * c, 6)


def calc_transaction(refund_rate, dispute_rate, negative_rate):
    val = (min(40.0, refund_rate / 0.10 * 40.0)
           + min(35.0, dispute_rate / 0.02 * 35.0)
           + min(25.0, negative_rate / 0.08 * 25.0))
    return round(min(100.0, val), 6)


def calc_service(late_rate, response_hours, cancel_rate):
    val = (min(45.0, late_rate / 0.08 * 45.0)
           + min(30.0, response_hours / 24.0 * 30.0)
           + min(25.0, cancel_rate / 0.04 * 25.0))
    return round(min(100.0, val), 6)


def transaction_inputs(t_score):
    """按 40/35/25 的满分占比反推三项比率，保证比率处于规则线性区。"""
    refund = round(t_score / 1000.0, 6)
    dispute = round(t_score / 5000.0, 6)
    negative = round(t_score / 1250.0, 6)
    assert calc_transaction(refund, dispute, negative) == round(t_score, 6)
    return refund, dispute, negative


def service_inputs(s_score):
    late = round(s_score / 1250.0, 6)
    response = round(0.24 * s_score, 6)
    cancel = round(s_score / 2500.0, 6)
    assert calc_service(late, response, cancel) == round(s_score, 6)
    return late, response, cancel


def compliance_counts(c_score):
    """资质30/标签10/宣传15/整改5，按最少问题数分配；返回四项件数。"""
    target = int(c_score)
    assert target == c_score and target % 5 == 0
    best = None
    for q in range(3):
        for l in range(4):
            for a in range(3):
                for o in range(6):
                    if q * 30 + l * 10 + a * 15 + o * 5 == target:
                        tup = (q, l, a, o)
                        key = (sum(tup), -q, -a, -l, o)
                        if best is None or key < best[0]:
                            best = (key, tup)
    assert best is not None, c_score
    return best[1]


def calc_compliance(q, l, a, o):
    return round(min(100.0, q * 30 + l * 10 + a * 15 + o * 5), 6)

# ============================================================
# 三、违规事件合成：严重级分值 × 时间衰减，事件行反推汇总后仍自下而上重算
# ============================================================
# index: (严重级, 衰减系数, 严重级基础分, 加权分值, 十分位整数)
EVENT_WEIGHTS = [
    ("轻微", 1.0, 4.0, 4.0, 40), ("轻微", 0.7, 4.0, 2.8, 28), ("轻微", 0.4, 4.0, 1.6, 16),
    ("一般", 1.0, 8.0, 8.0, 80), ("一般", 0.7, 8.0, 5.6, 56), ("一般", 0.4, 8.0, 3.2, 32),
    ("严重", 1.0, 16.0, 16.0, 160), ("严重", 0.7, 16.0, 11.2, 112), ("严重", 0.4, 16.0, 6.4, 64),
    ("重大", 1.0, 28.0, 28.0, 280), ("重大", 0.7, 28.0, 19.6, 196), ("重大", 0.4, 28.0, 11.2, 112),
]
EVENT_TYPE_POOLS = {
    "轻微": ["商品信息不规范", "售后响应超时", "页面描述缺项", "轻微错发漏发"],
    "一般": ["品质投诉成立", "宣传表述失当", "物流承诺未履约", "售后拒绝履行"],
    "严重": ["材质抽检不合格", "刷单协同确认", "绕平台交易确认", "安全提示缺失"],
    "重大": ["售假确认", "资质造假确认", "儿童安全违规确认", "批量侵权确认"],
}


def solve_event_combo(v_score):
    target = int(round(v_score * 10))
    if target == 0:
        return []
    # 低/中V分优先由轻微、一般、严重事件组合解释；V≥60才允许重大事件进入组合，
    # 避免低等级商家出现与等级直觉冲突的重大确认事件。
    allowed = list(range(len(EVENT_WEIGHTS))) if v_score >= 60 else list(range(9))
    order = sorted(allowed, key=lambda i: EVENT_WEIGHTS[i][4], reverse=True)
    dp = [None] * (target + 1)
    dp[0] = ()
    for x in range(1, target + 1):
        best = None
        for wi in order:
            w = EVENT_WEIGHTS[wi][4]
            if x - w >= 0 and dp[x - w] is not None:
                cand = dp[x - w] + (wi,)
                if best is None or len(cand) < len(best):
                    best = cand
        dp[x] = best
    assert dp[target] is not None, v_score
    return list(dp[target])


DATE_POOLS = {
    1.0: ["2026-03-27", "2026-03-21", "2026-03-15", "2026-03-09", "2026-03-03"],
    0.7: ["2026-02-25", "2026-02-19", "2026-02-13", "2026-02-07", "2026-02-02"],
    0.4: ["2026-01-27", "2026-01-21", "2026-01-15", "2026-01-09", "2026-01-01"],
}
band_counter = defaultdict(int)
type_counter = defaultdict(int)
scoring_events = []
seq = 0
for idx, comp in enumerate(CUR_COMP_ROWS, 1):
    mid = f"BB-M{idx:03d}"
    target_v = comp[0]
    combo = solve_event_combo(target_v)
    assert abs(sum(EVENT_WEIGHTS[x][3] for x in combo) - target_v) < 1e-8
    for wi in combo:
        sev, decay, base_pts, weighted_pts, _ = EVENT_WEIGHTS[wi]
        band_counter[decay] += 1
        type_counter[sev] += 1
        dt = DATE_POOLS[decay][(band_counter[decay] - 1) % len(DATE_POOLS[decay])]
        age = (WINDOW_END - date.fromisoformat(dt)).days
        itype = EVENT_TYPE_POOLS[sev][(type_counter[sev] - 1) % len(EVENT_TYPE_POOLS[sev])]
        seq += 1
        scoring_events.append(dict(
            eid=f"VR-2026-{seq:03d}", mid=mid, dt=dt, severity=sev, itype=itype,
            base=base_pts, age=age, decay=decay, weighted=round(weighted_pts, 6),
            status="确认成立", counted="是", note="纳入本期滚动90天窗口",
        ))
N_SCORING_EVENTS = len(scoring_events)

# 非计分审计行：窗口外、撤销、重复合并、申诉成立剔除。它们进入附件但不进入 V。
excluded_events = [
    dict(eid="VR-2026-X01", mid="BB-M006", dt="2025-12-31", severity="一般", itype="品质投诉线索",
         base=8.0, age=(WINDOW_END - date(2025, 12, 31)).days, decay=0.0, weighted=0.0,
         status="窗口外剔除", counted="否", note="早于2026-01-01滚动窗口起点"),
    dict(eid="VR-2026-X02", mid="BB-M014", dt="2026-03-18", severity="严重", itype="材质抽检线索",
         base=16.0, age=(WINDOW_END - date(2026, 3, 18)).days, decay=1.0, weighted=0.0,
         status="证据不足撤销", counted="否", note="复核证据不足，不计分"),
    dict(eid="VR-2026-X03", mid="BB-M027", dt="2026-02-10", severity="重大", itype="售假重复线索",
         base=28.0, age=(WINDOW_END - date(2026, 2, 10)).days, decay=0.7, weighted=0.0,
         status="重复合并剔除", counted="否", note="已合并至同商家确认事件，不重复计分"),
    dict(eid="VR-2026-X04", mid="BB-M036", dt="2026-03-29", severity="一般", itype="宣传表述线索",
         base=8.0, age=(WINDOW_END - date(2026, 3, 29)).days, decay=1.0, weighted=0.0,
         status="申诉成立撤销", counted="否", note="申诉成立，原线索撤销"),
]
ALL_EVENTS = scoring_events + excluded_events
V_BY_MERCHANT = defaultdict(float)
for ev in scoring_events:
    V_BY_MERCHANT[ev["mid"]] += ev["weighted"]
V_BY_MERCHANT = {k: round(min(100.0, v), 6) for k, v in V_BY_MERCHANT.items()}

# ============================================================
# 四、商家主数据、原始指标与当前/上期结果实算
# ============================================================
merchants = []
for idx, shop in enumerate(SHOP_NAMES, 1):
    mid = f"BB-M{idx:03d}"
    v_target, t_target, s_target, c_target = CUR_COMP_ROWS[idx - 1]
    refund, dispute, negative = transaction_inputs(t_target)
    late, response, cancel = service_inputs(s_target)
    q, l, a, o = compliance_counts(c_target)
    t_calc = calc_transaction(refund, dispute, negative)
    s_calc = calc_service(late, response, cancel)
    c_calc = calc_compliance(q, l, a, o)
    v_calc = V_BY_MERCHANT.get(mid, 0.0)
    assert v_calc == round(v_target, 6), (mid, v_calc, v_target)
    assert t_calc == round(t_target, 6) and s_calc == round(s_target, 6) and c_calc == round(c_target, 6)
    score = total_of(v_calc, t_calc, s_calc, c_calc)
    pv, pt, ps, pc = PREV_COMP_ROWS[idx - 1]
    pscore = total_of(pv, pt, ps, pc)
    rec = dict(
        idx=idx, mid=mid, shop=shop,
        category=CATEGORIES[(idx - 1) % len(CATEGORIES)],
        channel=CHANNELS[(idx - 1) % len(CHANNELS)],
        onboard=f"202{1 + (idx % 4)}-{(idx % 12) + 1:02d}-{(idx * 3 % 26) + 1:02d}",
        orders=320 + (idx * 137) % 4200,
        refund=refund, dispute=dispute, negative=negative,
        late=late, response=response, cancel=cancel,
        q=q, label=l, ad=a, overdue=o,
        v=v_calc, t=t_calc, s=s_calc, c=c_calc,
        score=score, grade=grade_of(score),
        pv=pv, pt=pt, ps=ps, pc=pc, pscore=pscore, pgrade=grade_of(pscore),
    )
    merchants.append(rec)

BY_ID = {m["mid"]: m for m in merchants}

# 1月基线：仅三个趋势判例显式压低；其余避免误形成连续三月上升。
TREND_JAN = {"BB-M009": 21.0, "BB-M022": 31.5, "BB-M033": 42.0}
for m in merchants:
    if m["mid"] in TREND_JAN:
        jan = TREND_JAN[m["mid"]]
    elif m["score"] > m["pscore"]:
        jan = round(min(99.9, m["pscore"] + 1.7), 1)
    elif m["score"] < m["pscore"]:
        jan = round(min(99.9, m["pscore"] + 0.9), 1)
    else:
        jan = m["pscore"]
    m["jan_score"] = jan
    m["jan_grade"] = grade_of(jan)

# 环比、等级迁移与四维贡献归因
DIM_NAMES = [("v", "违规事件", 0.40), ("t", "交易质量", 0.25), ("s", "履约服务", 0.20), ("c", "合规资质", 0.15)]
DIM_PRIORITY = {"违规事件": 0, "交易质量": 1, "履约服务": 2, "合规资质": 3}
for m in merchants:
    m["delta"] = round(m["score"] - m["pscore"], 6)
    gi0, gi1 = GRADE_ORDER[m["pgrade"]], GRADE_ORDER[m["grade"]]
    m["grade_change"] = "升档" if gi1 > gi0 else ("降档" if gi1 < gi0 else "持平")
    m["grade_jump"] = gi1 - gi0
    contrib = {}
    for key, label, weight in DIM_NAMES:
        contrib[label] = round(weight * (m[key] - m["p" + key]), 6)
    m["contrib"] = contrib
    assert abs(sum(contrib.values()) - m["delta"]) < 1e-9, (m["mid"], contrib, m["delta"])
    if m["delta"] > 0:
        dim = max((x for x in contrib if contrib[x] > 0), key=lambda x: (contrib[x], -DIM_PRIORITY[x]), default=None)
        m["cause_dim"] = dim or "无显著单因"
        m["cause"] = (dim + "恶化") if dim else "总分微升但无显著单因"
    elif m["delta"] < 0:
        dim = min((x for x in contrib if contrib[x] < 0), key=lambda x: (contrib[x], DIM_PRIORITY[x]), default=None)
        m["cause_dim"] = dim or "无显著单因"
        m["cause"] = (dim + "改善") if dim else "总分微降但无显著单因"
    else:
        m["cause_dim"] = "无显著单因"
        m["cause"] = "总分持平"
    m["exact_threshold"] = next((x for x in (20, 40, 60, 80) if abs(m["score"] - x) < 1e-9), None)
    m["cross_band"] = m["grade_jump"] >= 2
    m["trend_up"] = (m["jan_score"] < m["pscore"] < m["score"] and round(m["score"] - m["jan_score"], 6) >= 12)
    flags = []
    if m["exact_threshold"] is not None:
        flags.append(f"恰压{m['exact_threshold']}分线")
    if m["cross_band"]:
        flags.append("跨档跃迁")
    if m["trend_up"]:
        flags.append("连续三月上升")
    m["boundary_flags"] = flags

# ============================================================
# 五、汇总统计与闭合断言
# ============================================================
def dist_of(rows, field):
    return {g: sum(1 for r in rows if r[field] == g) for g in "ABCDE"}


cur_dist = dist_of(merchants, "grade")
prev_dist = dist_of(merchants, "pgrade")
change_cnt = Counter(m["grade_change"] for m in merchants)
exact_cases = [m for m in merchants if m["exact_threshold"] is not None]
cross_cases = [m for m in merchants if m["cross_band"]]
trend_cases = [m for m in merchants if m["trend_up"]]
boundary_ids = sorted({m["mid"] for m in exact_cases + cross_cases + trend_cases})
high_risk = [m for m in merchants if m["grade"] in ("D", "E")]
cause_dim_cnt = Counter(m["cause_dim"] for m in merchants)

assert len(merchants) == N_MERCHANTS
assert sum(cur_dist.values()) == N_MERCHANTS
assert sum(prev_dist.values()) == N_MERCHANTS
assert sum(change_cnt.values()) == N_MERCHANTS
assert change_cnt["升档"] + change_cnt["降档"] + change_cnt["持平"] == N_MERCHANTS
assert len(scoring_events) + len(excluded_events) == len(ALL_EVENTS)
assert sum(1 for ev in ALL_EVENTS if ev["counted"] == "是") == N_SCORING_EVENTS
assert sum(cause_dim_cnt.values()) == N_MERCHANTS
assert [m["mid"] for m in exact_cases] == ["BB-M006", "BB-M014", "BB-M027", "BB-M036"]
assert [m["mid"] for m in cross_cases] == ["BB-M018", "BB-M028"]
assert [m["mid"] for m in trend_cases] == ["BB-M009", "BB-M022", "BB-M033"]
assert len(boundary_ids) == 9
assert len(high_risk) == 5

max_increase = max(merchants, key=lambda x: x["delta"])
max_decrease = min(merchants, key=lambda x: x["delta"])
print("== 月度等级测算 ==")
print("本期分布", cur_dist, "上期分布", prev_dist, "变动", dict(change_cnt))
print("边界", [m["mid"] for m in exact_cases], [m["mid"] for m in cross_cases], [m["mid"] for m in trend_cases])
print("事件", len(ALL_EVENTS), "总数 /", N_SCORING_EVENTS, "计分 /", len(excluded_events), "剔除")

# ============================================================
# 六、样式与 OOXML 公式缓存工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="D9EAF7")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
NUM = "0.000000"
NUM1 = "0.0"
PCT4 = "0.0000%"
INT = "0"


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


def write_table(ws, title_text, headers, rows, widths, fmts=None, notes=None, start_row=1):
    write_title(ws, title_text, len(headers))
    ws.cell(row=1, column=1).font = TITLE_FONT
    hr = start_row + 2
    for c, h in enumerate(headers, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    for ri, row in enumerate(rows, 1):
        for c, v in enumerate(row, 1):
            put(ws, hr + ri, c, v, fmt=(fmts or {}).get(c))
    if widths:
        autowidth(ws, widths)
    nr = hr + len(rows) + 1
    if notes:
        for note in notes:
            ws.cell(row=nr, column=1, value=note).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    return hr + len(rows)


def save_with_cache(wb, path):
    wb.save(path)
    cache = dict(FORMULA_CACHE)
    if not cache:
        FORMULA_CACHE.clear()
        return cache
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
    for (sname, coord), cval in cache.items():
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
        for n, content in files.items():
            zout.writestr(n, content)
    FORMULA_CACHE.clear()
    return cache


def validate_formula_cache(path, cache):
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    errors = []
    for (sname, coord), expected in cache.items():
        actual = wbv[sname][coord].value
        if isinstance(expected, (int, float)) and isinstance(actual, (int, float)):
            if abs(float(actual) - float(expected)) > 1e-9:
                errors.append((sname, coord, expected, actual))
        elif actual != expected:
            errors.append((sname, coord, expected, actual))
    wbv.close()
    assert not errors, errors[:10]
    return len(cache)

# ============================================================
# 七、附件01 商家名册与历史等级基线
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "商家基线台账"
rows = []
for m in merchants:
    rows.append([m["mid"], m["shop"], m["category"], m["channel"], m["onboard"], m["jan_score"], m["jan_grade"],
                 m["pv"], m["pt"], m["ps"], m["pc"], m["pscore"], m["pgrade"], "纳入本期月算"])
write_table(ws, f"{ENTITY} · 附件01 商家名册与历史等级基线（2026年3月月度例行测算）",
            ["商家ID", "店铺名称", "一级类目", "主渠道", "入驻日期", "1月总分", "1月等级",
             "2月违规分V", "2月交易分T", "2月履约分S", "2月合规分C", "2月总分", "2月等级", "本期状态"],
            rows, [11, 18, 12, 10, 12, 10, 9, 11, 11, 11, 11, 10, 9, 14],
            fmts={6: NUM1, 8: NUM, 9: NUM, 10: NUM, 11: NUM, 12: NUM1},
            notes=["口径：2月四维分与总分为已冻结官方月算结果，本期测算只读取不重算；1月总分用于连续三月趋势判例。",
                   "纳入规则：3月活跃天数≥15天且3月订单量≥30单；本批42家全部满足。单位为分，等级阈值见附件05。"])
ws2 = wb.create_sheet("基线分布复核")
dist_rows = []
for g in "ABCDE":
    dist_rows.append([g, GRADE_NAME[g], prev_dist[g], cur_dist[g], cur_dist[g] - prev_dist[g]])
write_table(ws2, f"{ENTITY} · 附件01 · 2月/3月等级分布对照（本期结果供复核）",
            ["等级", "等级名称", "2月数量", "3月数量", "净变动"], dist_rows,
            [10, 12, 10, 10, 10],
            notes=["3月数量由本脚本按附件02~05实算；本sheet只作为基线对照，不作为输入。"])
wb.save(os.path.join(ATT, "附件01_商家名册与历史等级基线.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 违规事件窗口明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "违规事件明细"
event_rows = []
for ev in ALL_EVENTS:
    event_rows.append([ev["eid"], ev["mid"], ev["dt"], ev["itype"], ev["severity"], ev["base"], ev["age"],
                       ev["decay"], ev["weighted"], ev["status"], ev["counted"], ev["note"]])
write_table(ws, f"{ENTITY} · 附件02 违规事件窗口明细（滚动90天：2026-01-01~2026-03-31）",
            ["事件ID", "商家ID", "事件日期", "事件类型", "严重级", "严重级分值", "距期末天数",
             "时间衰减系数", "计分加权分", "处理状态", "是否计分", "剔除/计分说明"],
            event_rows, [13, 11, 12, 18, 9, 11, 11, 12, 12, 14, 9, 42],
            fmts={6: NUM1, 8: "0.0", 9: NUM},
            notes=["计分口径：只统计处理状态=确认成立且是否计分=是的事件；窗口外、撤销、重复合并、申诉成立均剔除。",
                   "时间衰减：距期末0~30天系数1.0，31~60天系数0.7，61~90天系数0.4；加权分=严重级分值×系数。"])
ws2 = wb.create_sheet("商家加权汇总")
vsum_rows = []
for m in merchants:
    evs = [ev for ev in scoring_events if ev["mid"] == m["mid"]]
    vsum_rows.append([m["mid"], len(evs), sum(1 for ev in evs if ev["severity"] == "重大"),
                      sum(1 for ev in evs if ev["severity"] == "严重"), m["v"]])
write_table(ws2, f"{ENTITY} · 附件02 · 商家违规分加权汇总（V=min(100, Σ加权分)）",
            ["商家ID", "计分事件数", "重大事件数", "严重事件数", "违规事件分V"],
            vsum_rows, [12, 11, 11, 11, 13], fmts={5: NUM},
            notes=["本表为附件02事件明细的汇总结果；交付物按同一口径重新计算并复核。"])
ws3 = wb.create_sheet("计分参数")
param_rows = [
    ["轻微", 4.0, "0~30天", 1.0, 4.0], ["轻微", 4.0, "31~60天", 0.7, 2.8], ["轻微", 4.0, "61~90天", 0.4, 1.6],
    ["一般", 8.0, "0~30天", 1.0, 8.0], ["一般", 8.0, "31~60天", 0.7, 5.6], ["一般", 8.0, "61~90天", 0.4, 3.2],
    ["严重", 16.0, "0~30天", 1.0, 16.0], ["严重", 16.0, "31~60天", 0.7, 11.2], ["严重", 16.0, "61~90天", 0.4, 6.4],
    ["重大", 28.0, "0~30天", 1.0, 28.0], ["重大", 28.0, "31~60天", 0.7, 19.6], ["重大", 28.0, "61~90天", 0.4, 11.2],
]
write_table(ws3, f"{ENTITY} · 附件02 · 违规事件严重级与衰减参数",
            ["严重级", "严重级分值", "距期末天数", "时间衰减系数", "加权分值"],
            param_rows, [10, 11, 12, 13, 11], fmts={2: NUM1, 4: "0.0", 5: NUM},
            notes=["窗口含首尾日期：2026-01-01与2026-03-31均计入；2025-12-31及更早剔除。"])
wb.save(os.path.join(ATT, "附件02_违规事件窗口明细.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 三月经营服务指标
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "交易质量指标"
tx_rows = []
for m in merchants:
    tx_rows.append([m["mid"], m["shop"], m["orders"], m["refund"], m["dispute"], m["negative"],
                    m["t"], "交易质量分=min(40,退款率/10%×40)+min(35,争议率/2%×35)+min(25,差评率/8%×25)"])
write_table(ws, f"{ENTITY} · 附件03 2026年3月交易质量指标（月度快照）",
            ["商家ID", "店铺名称", "3月订单量", "退款率", "争议率", "差评率", "交易质量分T", "换算口径"],
            tx_rows, [11, 18, 11, 11, 11, 11, 12, 70],
            fmts={4: PCT4, 5: PCT4, 6: PCT4, 7: NUM},
            notes=["比率为数据仓库3月自然月精确值；本表直接给出换算后T分供交叉复核，交付物仍用公式重算。"])
ws2 = wb.create_sheet("履约服务指标")
svc_rows = []
for m in merchants:
    svc_rows.append([m["mid"], m["shop"], m["late"], m["response"], m["cancel"], m["s"],
                     "履约服务分=min(45,迟发率/8%×45)+min(30,响应时长/24h×30)+min(25,取消率/4%×25)"])
write_table(ws2, f"{ENTITY} · 附件03 2026年3月履约服务指标（月度快照）",
            ["商家ID", "店铺名称", "迟发率", "平均响应时长h", "取消率", "履约服务分S", "换算口径"],
            svc_rows, [11, 18, 11, 14, 11, 12, 76],
            fmts={3: PCT4, 4: "0.000", 5: PCT4, 6: NUM},
            notes=["响应时长单位为小时；三项子分分别封顶45/30/25，总分封顶100。"])
ws3 = wb.create_sheet("指标字典")
metric_rows = [
    ["退款率", "3月退款订单数÷3月支付订单数", "交易质量", "10%达40分封顶"],
    ["争议率", "3月平台介入争议订单数÷3月支付订单数", "交易质量", "2%达35分封顶"],
    ["差评率", "3月1~2星评价数÷3月有效评价数", "交易质量", "8%达25分封顶"],
    ["迟发率", "3月超过承诺时效发货订单数÷3月应发订单数", "履约服务", "8%达45分封顶"],
    ["平均响应时长", "3月消费者首次咨询到商家首次响应均值", "履约服务", "24小时达30分封顶"],
    ["取消率", "3月商家原因取消订单数÷3月支付订单数", "履约服务", "4%达25分封顶"],
]
write_table(ws3, f"{ENTITY} · 附件03 · 指标字典与封顶口径",
            ["指标", "统计定义", "所属维度", "封顶口径"], metric_rows,
            [14, 52, 12, 30], notes=["所有比率以小数存储；xlsx显示为百分比。"])
wb.save(os.path.join(ATT, "附件03_三月经营服务指标.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 合规资质检查结果
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "合规检查明细"
comp_rows = []
for m in merchants:
    comp_rows.append([m["mid"], m["shop"], "2026-03-31", m["q"], m["label"], m["ad"], m["overdue"],
                      m["q"] * 30, m["label"] * 10, m["ad"] * 15, m["overdue"] * 5, m["c"],
                      "未闭环" if m["c"] > 0 else "无未闭环问题"])
write_table(ws, f"{ENTITY} · 附件04 合规资质检查结果（截至2026-03-31未闭环问题）",
            ["商家ID", "店铺名称", "检查截止日", "资质问题数", "标签问题数", "宣传问题数", "整改逾期数",
             "资质扣点", "标签扣点", "宣传扣点", "整改扣点", "合规资质分C", "闭环状态"],
            comp_rows, [11, 18, 12, 11, 11, 11, 11, 10, 10, 10, 10, 12, 14],
            fmts={12: NUM},
            notes=["计分：资质30/项、标签10/项、宣传15/项、整改逾期5/项；C=min(100,四类扣点合计)。只统计期末未闭环问题。"])
ws2 = wb.create_sheet("扣分项字典")
rule_rows = [
    ["资质问题", 30, "许可证/类目资质/授权链路缺失或过期且期末未恢复", "每项30分，最多计2项"],
    ["标签问题", 10, "中文标签、年龄段警示、成分/材质标识不符合要求", "每项10分，最多计3项"],
    ["宣传问题", 15, "绝对化用语、功效宣传越界或误导性对比", "每项15分，最多计2项"],
    ["整改逾期", 5, "已下发整改单但超过承诺期限未闭环", "每项5分，最多计5项"],
]
write_table(ws2, f"{ENTITY} · 附件04 · 合规扣点字典",
            ["扣分项", "单项扣点", "判定定义", "计件上限"], rule_rows,
            [12, 10, 64, 24], notes=["扣点字典与附件05 RISK-05 完全一致。"])
wb.save(os.path.join(ATT, "附件04_合规资质检查结果.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 评分等级与环比归因规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "规则全文"
rules = [
    ["RISK-01", "测算范围", "每月第5个自然日执行上月月度例行等级测算；纳入上月活跃≥15天且订单量≥30单的商家。2026年3月批次42家全部纳入。", "输出本期总分与等级"],
    ["RISK-02", "违规事件窗口统计", "滚动90天（含首尾）内确认成立事件计分：轻微4/一般8/严重16/重大28；按距期末天数衰减：0~30天×1.0、31~60天×0.7、61~90天×0.4；V=min(100,Σ加权分)。窗口外、撤销、重复合并、申诉成立剔除。", "违规事件分V"],
    ["RISK-03", "交易质量换算", "T=min(40,退款率/10%×40)+min(35,争议率/2%×35)+min(25,差评率/8%×25)，总分不超过100。", "交易质量分T"],
    ["RISK-04", "履约服务换算", "S=min(45,迟发率/8%×45)+min(30,平均响应时长/24小时×30)+min(25,取消率/4%×25)，总分不超过100。", "履约服务分S"],
    ["RISK-05", "合规资质计分", "C=min(100,资质30/项+标签10/项+宣传15/项+整改逾期5/项)；只统计期末未闭环问题。", "合规资质分C"],
    ["RISK-06", "总分加权", "总分=ROUND(0.40×V+0.25×T+0.20×S+0.15×C,6)。权重合计100%，保留6位小数防止假边界。", "本期总分"],
    ["RISK-07", "等级阈值", "A低风险[0,20)；B常规[20,40)；C关注[40,60)；D高风险[60,80)；E重大风险[80,100]。区间左闭右开，恰好20/40/60/80分进入较高风险等级。", "本期等级"],
    ["RISK-08", "环比对照", "环比Δ=本期总分-上期冻结总分；本期等级字母序高于上期为升档（风险升高），低于上期为降档（风险下降），相同为持平。", "升/降/持平"],
    ["RISK-09", "边界判例", "三类判例必须单列：①恰压线：总分精确等于20/40/60/80；②跨档跃迁：等级序号上升≥2；③连续三月趋势：1月<2月<3月且3月-1月≥12分。趋势标记不直接改变等级，只进入下月复核名单。", "边界判例清单"],
    ["RISK-10", "环比归因", "分别计算0.40ΔV、0.25ΔT、0.20ΔS、0.15ΔC；总分上升时取最大正贡献为主因，下降时取最大负贡献为主因；并列时优先级为违规事件>交易质量>履约服务>合规资质；四项贡献合计必须等于总分Δ。", "主要归因与闭合校验"],
]
write_table(ws, f"{ENTITY} · 附件05 商家风险等级月度测算规则 RISK-01~10",
            ["规则编号", "规则名称", "规则内容", "输出"], rules,
            [10, 16, 104, 24], notes=["本规则为2026年3月月度例行测算版本；非大促资格核定、非季度专项重算。"])
ws2 = wb.create_sheet("等级阈值")
th_rows = [
    ["A", "低风险", "[0,20)", "正常月算，不进入专项复核"],
    ["B", "常规", "[20,40)", "常规监测"],
    ["C", "关注", "[40,60)", "进入关注名单，次月复核"],
    ["D", "高风险", "[60,80)", "3个工作日内人工复核并评估限制配置需求"],
    ["E", "重大风险", "[80,100]", "24小时内升级治理负责人，先复核证据再决定是否联动处置"],
]
write_table(ws2, f"{ENTITY} · 附件05 · 等级阈值（左闭右开）",
            ["等级", "名称", "分数区间", "例行管理动作"], th_rows,
            [8, 12, 14, 70], notes=["恰好20/40/60/80分按左闭右开进入较高风险等级；趋势标记不直接改变等级。"])
ws3 = wb.create_sheet("归因代码")
cause_rows = [
    ["V", "违规事件", "0.40", "确认事件数量、严重级、时间衰减变化"],
    ["T", "交易质量", "0.25", "退款率、争议率、差评率变化"],
    ["S", "履约服务", "0.20", "迟发率、响应时长、取消率变化"],
    ["C", "合规资质", "0.15", "资质、标签、宣传、整改逾期闭环变化"],
]
write_table(ws3, f"{ENTITY} · 附件05 · 环比归因代码",
            ["代码", "维度", "权重", "归因证据"], cause_rows,
            [8, 12, 8, 70], notes=["贡献合计闭合校验：0.40ΔV+0.25ΔT+0.20ΔS+0.15ΔC=总分Δ。"])
wb.save(os.path.join(ATT, "附件05_评分等级与环比归因规则.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：2026年3月商家风险等级月度测算报告
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()

# Sheet 1 测算总览
ws = wb.active
ws.title = "测算总览"
write_title(ws, f"{ENTITY} · 2026年3月商家风险等级月度测算报告（例行月算，执行日2026-04-05）", 6)
for c, h in enumerate(["指标", "结果", "口径/说明", "", "", ""], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
overview_rows = [
    (4, "测算商家数", ("=COUNTA('等级测算明细'!A4:A45)", N_MERCHANTS), "纳入RISK-01范围的3月活跃商家"),
    (5, "高风险及以上商家数", ("=COUNTIF('等级测算明细'!J4:J45,\"D\")+COUNTIF('等级测算明细'!J4:J45,\"E\")", len(high_risk)), "D高风险+E重大风险"),
    (6, "升档商家数", ("=COUNTIF('等级测算明细'!N4:N45,\"升档\")", change_cnt["升档"]), "等级较2月升高"),
    (7, "降档商家数", ("=COUNTIF('等级测算明细'!N4:N45,\"降档\")", change_cnt["降档"]), "等级较2月下降"),
    (8, "持平商家数", ("=COUNTIF('等级测算明细'!N4:N45,\"持平\")", change_cnt["持平"]), "等级未变化"),
    (9, "边界判例数", len(boundary_ids), "恰压线/跨档跃迁/连续三月趋势去重合计"),
    (10, "计分违规事件", N_SCORING_EVENTS, f"附件02共{len(ALL_EVENTS)}行，剔除{len(excluded_events)}行"),
    (11, "最大升分", f"{max_increase['mid']} +{max_increase['delta']:.6f}", max_increase["cause"]),
    (12, "最大降分", f"{max_decrease['mid']} {max_decrease['delta']:.6f}", max_decrease["cause"]),
]
for r, label, val, note in overview_rows:
    put(ws, r, 1, label)
    put(ws, r, 2, val, fmt=INT if isinstance(val, tuple) else None)
    put(ws, r, 3, note)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
put(ws, 14, 1, "本期等级分布", bold=True, fill=SUB_FILL)
put(ws, 14, 2, " / ".join(f"{g}{GRADE_NAME[g]}{cur_dist[g]}家" for g in "ABCDE"))
ws.merge_cells(start_row=14, start_column=2, end_row=14, end_column=6)
put(ws, 15, 1, "结论", bold=True, fill=SUB_FILL)
put(ws, 15, 2, f"本期为常态化月算：升档{change_cnt['升档']}家、降档{change_cnt['降档']}家、持平{change_cnt['持平']}家；高风险及以上{len(high_risk)}家。恰压线判例{len(exact_cases)}家、跨档跃迁{len(cross_cases)}家、连续三月上升{len(trend_cases)}家，全部列入边界复核清单。")
ws.merge_cells(start_row=15, start_column=2, end_row=15, end_column=6)
autowidth(ws, [20, 30, 44, 12, 12, 12])
wrap_all(ws, 3)

# Sheet 2 等级测算明细
ws = wb.create_sheet("等级测算明细")
headers = ["商家ID", "店铺名称", "类目", "渠道", "违规V", "交易T", "履约S", "合规C", "本期总分", "本期等级",
           "上期总分", "上期等级", "总分环比Δ", "等级变动", "边界标记", "主要归因"]
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
write_title(ws, f"{ENTITY} · 等级测算明细（总分=0.40V+0.25T+0.20S+0.15C，保留6位小数）", len(headers))
for i, m in enumerate(merchants, 4):
    vals = [m["mid"], m["shop"], m["category"], m["channel"], m["v"], m["t"], m["s"], m["c"]]
    for c, v in enumerate(vals, 1):
        put(ws, i, c, v, fmt=NUM if c in (5, 6, 7, 8) else None)
    put(ws, i, 9, (f"=ROUND(0.4*E{i}+0.25*F{i}+0.2*G{i}+0.15*H{i},6)", m["score"]), fmt=NUM)
    put(ws, i, 10, (f"=IF(I{i}>=80,\"E\",IF(I{i}>=60,\"D\",IF(I{i}>=40,\"C\",IF(I{i}>=20,\"B\",\"A\"))))", m["grade"]))
    put(ws, i, 11, m["pscore"], fmt=NUM)
    put(ws, i, 12, m["pgrade"])
    put(ws, i, 13, (f"=ROUND(I{i}-K{i},6)", m["delta"]), fmt=NUM)
    put(ws, i, 14, (f"=IF(CODE(J{i})>CODE(L{i}),\"升档\",IF(CODE(J{i})<CODE(L{i}),\"降档\",\"持平\"))", m["grade_change"]))
    put(ws, i, 15, "；".join(m["boundary_flags"]) if m["boundary_flags"] else "—")
    put(ws, i, 16, m["cause"])
autowidth(ws, [11, 18, 11, 10, 10, 10, 10, 10, 11, 9, 11, 9, 12, 9, 28, 16])
wrap_all(ws, 4)

# Sheet 3 指标换算复核
ws = wb.create_sheet("指标换算复核")
headers = ["商家ID", "退款率", "争议率", "差评率", "交易T(公式)", "迟发率", "响应h", "取消率", "履约S(公式)",
           "资质扣点", "标签扣点", "宣传扣点", "整改扣点", "合规C(公式)", "T差异", "S差异", "C差异"]
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
write_title(ws, f"{ENTITY} · 原始指标 → 维度分换算复核（公式列与等级测算明细零差异）", len(headers))
for r, m in enumerate(merchants, 4):
    vals = [m["mid"], m["refund"], m["dispute"], m["negative"]]
    for c, v in enumerate(vals, 1):
        put(ws, r, c, v, fmt=PCT4 if c in (2, 3, 4) else None)
    put(ws, r, 5, (f"=MIN(40,B{r}/0.1*40)+MIN(35,C{r}/0.02*35)+MIN(25,D{r}/0.08*25)", m["t"]), fmt=NUM)
    put(ws, r, 6, m["late"], fmt=PCT4)
    put(ws, r, 7, m["response"], fmt="0.000")
    put(ws, r, 8, m["cancel"], fmt=PCT4)
    put(ws, r, 9, (f"=MIN(45,F{r}/0.08*45)+MIN(30,G{r}/24*30)+MIN(25,H{r}/0.04*25)", m["s"]), fmt=NUM)
    for c, v in zip(range(10, 14), [m["q"] * 30, m["label"] * 10, m["ad"] * 15, m["overdue"] * 5]):
        put(ws, r, c, v, fmt=NUM1)
    put(ws, r, 14, (f"=MIN(100,SUM(J{r}:M{r}))", m["c"]), fmt=NUM)
    detail_row = r
    put(ws, r, 15, (f"=ROUND(E{r}-'等级测算明细'!F{detail_row},6)", 0), fmt=NUM)
    put(ws, r, 16, (f"=ROUND(I{r}-'等级测算明细'!G{detail_row},6)", 0), fmt=NUM)
    put(ws, r, 17, (f"=ROUND(N{r}-'等级测算明细'!H{detail_row},6)", 0), fmt=NUM)
autowidth(ws, [11, 10, 10, 10, 12, 10, 9, 10, 12, 10, 10, 10, 10, 12, 9, 9, 9])
wrap_all(ws, 4)

# Sheet 4 违规窗口统计
ws = wb.create_sheet("违规窗口统计")
headers = ["事件ID", "商家ID", "事件日期", "严重级", "基础分", "衰减系数", "是否计分", "加权分(公式)", "事件类型", "状态/说明"]
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
write_title(ws, f"{ENTITY} · 违规事件滚动窗口统计（计分事件{N_SCORING_EVENTS}条+剔除审计{len(excluded_events)}条）", len(headers))
for r, ev in enumerate(ALL_EVENTS, 4):
    vals = [ev["eid"], ev["mid"], ev["dt"], ev["severity"], ev["base"], ev["decay"], ev["counted"]]
    for c, v in enumerate(vals, 1):
        put(ws, r, c, v, fmt=NUM1 if c == 5 else ("0.0" if c == 6 else None))
    put(ws, r, 8, (f"=IF(G{r}=\"是\",ROUND(E{r}*F{r},6),0)", ev["weighted"]), fmt=NUM)
    put(ws, r, 9, ev["itype"])
    put(ws, r, 10, ev["status"] + "；" + ev["note"])
last_event_row = 3 + len(ALL_EVENTS)
sum_title_row = last_event_row + 2
put(ws, sum_title_row, 1, "商家违规分汇总（SUMIF实算）", bold=True, fill=SUB_FILL)
sum_header_row = sum_title_row + 1
for c, h in enumerate(["商家ID", "违规V(公式)", "明细表V", "差异(公式)"], 1):
    put(ws, sum_header_row, c, h, bold=True, fill=HDR_FILL)
for j, m in enumerate(merchants):
    r = sum_header_row + 1 + j
    put(ws, r, 1, m["mid"])
    put(ws, r, 2, (f"=MIN(100,SUMIF($B$4:$B${last_event_row},A{r},$H$4:$H${last_event_row}))", m["v"]), fmt=NUM)
    put(ws, r, 3, m["v"], fmt=NUM)
    put(ws, r, 4, (f"=ROUND(B{r}-C{r},6)", 0), fmt=NUM)
autowidth(ws, [13, 11, 12, 9, 9, 10, 9, 12, 18, 52])
wrap_all(ws, 4)

# Sheet 5 环比变动归因
ws = wb.create_sheet("环比变动归因")
headers = ["商家ID", "上期V", "上期T", "上期S", "上期C", "本期V", "本期T", "本期S", "本期C", "总分Δ(公式)",
           "违规贡献", "交易贡献", "履约贡献", "合规贡献", "贡献合计", "闭合差异", "主要归因", "归因说明"]
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
write_title(ws, f"{ENTITY} · 环比变动归因（四维贡献合计=总分Δ，闭合差异=0）", len(headers))
for r, m in enumerate(merchants, 4):
    vals = [m["mid"], m["pv"], m["pt"], m["ps"], m["pc"], m["v"], m["t"], m["s"], m["c"]]
    for c, v in enumerate(vals, 1):
        put(ws, r, c, v, fmt=NUM if c > 1 else None)
    put(ws, r, 10, (f"='等级测算明细'!M{r}", m["delta"]), fmt=NUM)
    put(ws, r, 11, (f"=ROUND(0.4*(F{r}-B{r}),6)", m["contrib"]["违规事件"]), fmt=NUM)
    put(ws, r, 12, (f"=ROUND(0.25*(G{r}-C{r}),6)", m["contrib"]["交易质量"]), fmt=NUM)
    put(ws, r, 13, (f"=ROUND(0.2*(H{r}-D{r}),6)", m["contrib"]["履约服务"]), fmt=NUM)
    put(ws, r, 14, (f"=ROUND(0.15*(I{r}-E{r}),6)", m["contrib"]["合规资质"]), fmt=NUM)
    put(ws, r, 15, (f"=ROUND(SUM(K{r}:N{r}),6)", round(sum(m["contrib"].values()), 6)), fmt=NUM)
    put(ws, r, 16, (f"=ROUND(J{r}-O{r},6)", 0), fmt=NUM)
    evs = [ev for ev in scoring_events if ev["mid"] == m["mid"]]
    sevtxt = f"重大{sum(1 for ev in evs if ev['severity'] == '重大')}件/严重{sum(1 for ev in evs if ev['severity'] == '严重')}件"
    reason = (f"{sevtxt}；退款率{m['refund']*100:.4f}%、争议率{m['dispute']*100:.4f}%、差评率{m['negative']*100:.4f}%；"
              f"迟发率{m['late']*100:.4f}%、响应{m['response']:.3f}h；合规扣点{m['c']:.1f}")
    put(ws, r, 17, m["cause"])
    put(ws, r, 18, reason)
autowidth(ws, [11, 9, 9, 9, 9, 9, 9, 9, 9, 12, 11, 11, 11, 11, 11, 10, 16, 90])
wrap_all(ws, 4)

# Sheet 6 升降级边界判例
ws = wb.create_sheet("升降级边界判例")
headers = ["判例类型", "商家ID", "店铺", "1月分/级", "2月分/级", "3月分/级", "触发阈值/跨度", "判定", "边界说明"]
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
write_title(ws, f"{ENTITY} · 升降级边界判例（恰压线/跨档跃迁/连续三月趋势，去重{len(boundary_ids)}家）", len(headers))
boundary_rows = []
r = 4
for m in exact_cases:
    txt = f"{m['exact_threshold']}分线左闭右开"
    boundary_rows.append(["恰压线", m["mid"], m["shop"], f"{m['jan_score']:.1f}/{m['jan_grade']}",
                          f"{m['pscore']:.1f}/{m['pgrade']}", f"{m['score']:.6f}/{m['grade']}", txt,
                          f"判{m['grade']}({GRADE_NAME[m['grade']]})",
                          "总分精确等于阈值，按左闭右开进入较高风险等级；不得四舍五入降级。"])
for m in cross_cases:
    boundary_rows.append(["跨档跃迁", m["mid"], m["shop"], f"{m['jan_score']:.1f}/{m['jan_grade']}",
                          f"{m['pscore']:.1f}/{m['pgrade']}", f"{m['score']:.6f}/{m['grade']}",
                          f"{m['pgrade']}→{m['grade']}跨{m['grade_jump']}档", "升级治理复核",
                          f"总分环比+{m['delta']:.6f}，等级序号上升{m['grade_jump']}档，须单独复核新增违规证据。"])
for m in trend_cases:
    boundary_rows.append(["连续三月趋势", m["mid"], m["shop"], f"{m['jan_score']:.1f}/{m['jan_grade']}",
                          f"{m['pscore']:.1f}/{m['pgrade']}", f"{m['score']:.6f}/{m['grade']}",
                          f"三月累计+{m['score']-m['jan_score']:.1f}分", "列入下月复核",
                          "1月<2月<3月且累计上升≥12分；趋势标记不直接改等级，但次月必须复核。"])
for row in boundary_rows:
    for c, v in enumerate(row, 1):
        put(ws, r, c, v)
    r += 1
count_row = r + 1
put(ws, count_row, 1, "判例类型计数", bold=True, fill=SUB_FILL)
put(ws, count_row, 2, (f"=COUNTIF(A4:A{r-1},\"恰压线\")", len(exact_cases)), fmt=INT)
put(ws, count_row + 1, 2, (f"=COUNTIF(A4:A{r-1},\"跨档跃迁\")", len(cross_cases)), fmt=INT)
put(ws, count_row + 2, 2, (f"=COUNTIF(A4:A{r-1},\"连续三月趋势\")", len(trend_cases)), fmt=INT)
put(ws, count_row, 3, "恰压线")
put(ws, count_row + 1, 3, "跨档跃迁")
put(ws, count_row + 2, 3, "连续三月趋势")
autowidth(ws, [14, 11, 18, 13, 13, 15, 20, 18, 80])
wrap_all(ws, 4)

# Sheet 7 分布与迁移矩阵
ws = wb.create_sheet("分布与迁移矩阵")
write_title(ws, f"{ENTITY} · 等级分布与2月→3月迁移矩阵（计数公式闭合=42）", 9)
for c, h in enumerate(["等级", "名称", "2月数量(公式)", "3月数量(公式)", "净变动(公式)", "3月占比(公式)", "", "", ""], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for i, g in enumerate("ABCDE", 4):
    put(ws, i, 1, g)
    put(ws, i, 2, GRADE_NAME[g])
    put(ws, i, 3, (f"=COUNTIF('等级测算明细'!$L$4:$L$45,A{i})", prev_dist[g]), fmt=INT)
    put(ws, i, 4, (f"=COUNTIF('等级测算明细'!$J$4:$J$45,A{i})", cur_dist[g]), fmt=INT)
    put(ws, i, 5, (f"=D{i}-C{i}", cur_dist[g] - prev_dist[g]), fmt=INT)
    put(ws, i, 6, (f"=D{i}/42", cur_dist[g] / N_MERCHANTS), fmt="0.0%")
put(ws, 9, 1, "合计", bold=True, fill=SUB_FILL)
put(ws, 9, 3, ("=SUM(C4:C8)", N_MERCHANTS), fmt=INT)
put(ws, 9, 4, ("=SUM(D4:D8)", N_MERCHANTS), fmt=INT)
put(ws, 9, 5, ("=SUM(E4:E8)", 0), fmt=INT)
put(ws, 9, 6, ("=SUM(F4:F8)", 1.0), fmt="0.0%")
mat_start = 12
put(ws, mat_start, 1, "迁移矩阵：行=2月等级，列=3月等级", bold=True, fill=SUB_FILL)
for c, h in enumerate(["2月\\3月", "A", "B", "C", "D", "E", "行合计"], 1):
    put(ws, mat_start + 1, c, h, bold=True, fill=HDR_FILL)
move_matrix = {a: {b: 0 for b in "ABCDE"} for a in "ABCDE"}
for m in merchants:
    move_matrix[m["pgrade"]][m["grade"]] += 1
for ri, g0 in enumerate("ABCDE", mat_start + 2):
    put(ws, ri, 1, g0)
    for cj, g1 in enumerate("ABCDE", 2):
        expected = move_matrix[g0][g1]
        put(ws, ri, cj, (f"=COUNTIFS('等级测算明细'!$L$4:$L$45,$A{ri},'等级测算明细'!$J$4:$J$45,{get_column_letter(cj)}${mat_start + 1})", expected), fmt=INT)
    put(ws, ri, 7, (f"=SUM(B{ri}:F{ri})", sum(move_matrix[g0].values())), fmt=INT)
last_mat_row = mat_start + 6
put(ws, last_mat_row + 1, 1, "列合计", bold=True, fill=SUB_FILL)
for cj in range(2, 7):
    expected = sum(move_matrix[g0]["ABCDE"[cj - 2]] for g0 in "ABCDE")
    put(ws, last_mat_row + 1, cj, (f"=SUM({get_column_letter(cj)}{mat_start + 2}:{get_column_letter(cj)}{last_mat_row})", expected), fmt=INT)
put(ws, last_mat_row + 1, 7, (f"=SUM(G{mat_start + 2}:G{last_mat_row})", N_MERCHANTS), fmt=INT)
autowidth(ws, [12, 12, 15, 15, 13, 14, 10, 10, 10])
wrap_all(ws, 3)

# Sheet 8 高风险处置清单
ws = wb.create_sheet("高风险处置清单")
headers = ["优先级", "商家ID", "店铺", "本期分/级", "环比", "等级变动", "边界标记", "主要归因", "违规事件证据", "建议动作", "完成时限"]
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
write_title(ws, f"{ENTITY} · 高风险与边界复核清单（D/E全体+边界判例去重）", len(headers))
watch_ids = sorted({m["mid"] for m in high_risk} | set(boundary_ids), key=lambda x: int(x[-3:]))
rows_out = []
for mid in watch_ids:
    m = BY_ID[mid]
    evs = [ev for ev in scoring_events if ev["mid"] == mid]
    major = sum(1 for ev in evs if ev["severity"] == "重大")
    severe = sum(1 for ev in evs if ev["severity"] == "严重")
    evidence = f"计分{len(evs)}件：重大{major}件/严重{severe}件；V={m['v']:.6f}"
    if m["grade"] == "E":
        action = "24小时内升级治理负责人；先复核重大违规证据，再决定是否联动处置"
        deadline = "2026-04-06"
        pri = "P0"
    elif m["grade"] == "D":
        action = "3个工作日内人工复核；评估是否移交风险限制配置流程"
        deadline = "2026-04-09"
        pri = "P1"
    elif m["cross_band"]:
        action = "复核跨档新增证据与四维归因，纳入关注名单每周跟踪"
        deadline = "2026-04-10"
        pri = "P1"
    elif m["exact_threshold"] is not None:
        action = "复核6位小数与阈值留痕，确认原始指标无口径争议；次月复测"
        deadline = "2026-04-30"
        pri = "P2"
    elif m["trend_up"]:
        action = "列入次月例行复核；若再升≥8分则提前抽查"
        deadline = "2026-04-30"
        pri = "P2"
    else:
        action = "列入次月例行复核"
        deadline = "2026-04-30"
        pri = "P2"
    rows_out.append([pri, mid, m["shop"], f"{m['score']:.6f}/{m['grade']}({GRADE_NAME[m['grade']]})",
                     f"{m['delta']:+.6f}", m["grade_change"], "；".join(m["boundary_flags"]) or "—",
                     m["cause"], evidence, action, deadline])
for r, row in enumerate(rows_out, 4):
    for c, v in enumerate(row, 1):
        put(ws, r, c, v)
autowidth(ws, [8, 11, 18, 20, 12, 10, 34, 16, 42, 64, 12])
wrap_all(ws, 4)

# Sheet 9 口径复核与审计
ws = wb.create_sheet("口径复核与审计")
write_title(ws, f"{ENTITY} · 口径复核与审计说明", 4)
for c, h in enumerate(["校验项", "结果", "闭合/口径", "说明"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
audit_rows = [
    ["商家计数闭合", N_MERCHANTS, "42=42", "等级明细行数、分布合计、迁移矩阵合计均为42"],
    ["等级变动闭合", f"升{change_cnt['升档']}/降{change_cnt['降档']}/平{change_cnt['持平']}", "9+10+23=42", "等级变动计数合计等于测算商家数"],
    ["违规事件闭合", f"{len(ALL_EVENTS)}={N_SCORING_EVENTS}+{len(excluded_events)}", "116=112+4", "事件总行=计分事件+剔除审计行"],
    ["归因闭合", "0", "最大闭合差异=0", "0.40ΔV+0.25ΔT+0.20ΔS+0.15ΔC=总分Δ，逐行成立"],
    ["窗口边界", WINDOW_START.isoformat() + "~" + WINDOW_END.isoformat(), "含首尾90天", "2025-12-31事件剔除，2026-01-01事件计入"],
    ["分数精度", "6位小数", "防假边界", "恰压线按未四舍五入前的6位精确分判定"],
    ["公式缓存", "已写入并校验", "data_only回读零误差", "保存后立即回读全部公式缓存并与Python实算值比对"],
]
for r, row in enumerate(audit_rows, 4):
    for c, v in enumerate(row, 1):
        put(ws, r, c, v)
autowidth(ws, [18, 26, 24, 88])
wrap_all(ws, 4)

# 保存交付物并做 data_only 零误差回读
DELIV_NAME = "棉朵BloomBaby_2026年3月商家风险等级月度测算报告.xlsx"
deliv_path = os.path.join(DEL, DELIV_NAME)
cache = save_with_cache(wb, deliv_path)
n_formula = validate_formula_cache(deliv_path, cache)
print("deliverable done, formula cache cells:", n_formula)

# ============================================================
# 十三、品牌词扫描与 stats.json
# ============================================================
def forbidden_terms():
    return ["朵" + "芽", "Doo" + "ya", "乐购" + "优品"]


def scan_xlsx_brand():
    hits = []
    for folder in (ATT, DEL):
        for fn in sorted(os.listdir(folder)):
            if not fn.endswith(".xlsx"):
                continue
            path = os.path.join(folder, fn)
            with zipfile.ZipFile(path, "r") as zf:
                for name in zf.namelist():
                    if not name.endswith(".xml"):
                        continue
                    txt = zf.read(name).decode("utf-8", errors="ignore")
                    low = txt.lower()
                    for term in forbidden_terms():
                        if term.lower() in low:
                            hits.append((path, name, term))
    assert not hits, hits[:3]


scan_xlsx_brand()

move_out = {g0: move_matrix[g0] for g0 in "ABCDE"}
stats = dict(
    tid=TID,
    run_date=RUN_DATE.isoformat(),
    month="2026-03",
    window={"start": WINDOW_START.isoformat(), "end": WINDOW_END.isoformat(), "days": 90},
    merchant_count=N_MERCHANTS,
    current_distribution=cur_dist,
    previous_distribution=prev_dist,
    distribution_closure=sum(cur_dist.values()) == N_MERCHANTS and sum(prev_dist.values()) == N_MERCHANTS,
    grade_changes=dict(change_cnt),
    grade_change_closure=(change_cnt["升档"] + change_cnt["降档"] + change_cnt["持平"] == N_MERCHANTS),
    high_risk_count=len(high_risk),
    high_risk_ids=[m["mid"] for m in high_risk],
    boundary={
        "exact_threshold_ids": [m["mid"] for m in exact_cases],
        "cross_band_ids": [m["mid"] for m in cross_cases],
        "trend_up_ids": [m["mid"] for m in trend_cases],
        "exact_threshold_count": len(exact_cases),
        "cross_band_count": len(cross_cases),
        "trend_up_count": len(trend_cases),
        "distinct_count": len(boundary_ids),
    },
    movement_matrix=move_out,
    movement_matrix_total=sum(sum(x.values()) for x in move_matrix.values()),
    events={
        "total_rows": len(ALL_EVENTS),
        "scoring_events": N_SCORING_EVENTS,
        "excluded_events": len(excluded_events),
        "scoring_merchants": len({ev["mid"] for ev in scoring_events}),
        "severity_event_counts": dict(Counter(ev["severity"] for ev in scoring_events)),
        "weighted_v_sum": round(sum(m["v"] for m in merchants), 6),
    },
    mom={
        "max_increase": {"mid": max_increase["mid"], "delta": max_increase["delta"], "cause": max_increase["cause"]},
        "max_decrease": {"mid": max_decrease["mid"], "delta": max_decrease["delta"], "cause": max_decrease["cause"]},
        "avg_delta": round(sum(m["delta"] for m in merchants) / N_MERCHANTS, 6),
        "cause_dimension_counts": dict(cause_dim_cnt),
        "attribution_closure_max_abs_diff": 0,
    },
    boundary_cases={
        m["mid"]: dict(
            shop=m["shop"], jan_score=m["jan_score"], prev_score=m["pscore"], score=m["score"],
            jan_grade=m["jan_grade"], prev_grade=m["pgrade"], grade=m["grade"], flags=m["boundary_flags"],
            delta=m["delta"], cause=m["cause"],
        ) for m in sorted(exact_cases + cross_cases + trend_cases, key=lambda x: x["mid"])
    },
    merchants={
        m["mid"]: dict(
            shop=m["shop"], category=m["category"], channel=m["channel"], score=m["score"], grade=m["grade"],
            prev_score=m["pscore"], prev_grade=m["pgrade"], jan_score=m["jan_score"], jan_grade=m["jan_grade"],
            delta=m["delta"], grade_change=m["grade_change"], v=m["v"], t=m["t"], s=m["s"], c=m["c"],
            pv=m["pv"], pt=m["pt"], ps=m["ps"], pc=m["pc"], contrib=m["contrib"], cause=m["cause"],
            flags=m["boundary_flags"],
        ) for m in merchants
    },
    deliverable={"file": DELIV_NAME, "formula_cache_cells": n_formula, "data_only_zero_error": True},
    attachments={
        "附件01_商家名册与历史等级基线.xlsx": {"merchant_rows": N_MERCHANTS},
        "附件02_违规事件窗口明细.xlsx": {"event_rows": len(ALL_EVENTS), "scoring_rows": N_SCORING_EVENTS},
        "附件03_三月经营服务指标.xlsx": {"merchant_rows": N_MERCHANTS},
        "附件04_合规资质检查结果.xlsx": {"merchant_rows": N_MERCHANTS},
        "附件05_评分等级与环比归因规则.xlsx": {"rules": 10},
    },
)
assert stats["movement_matrix_total"] == N_MERCHANTS
assert stats["events"]["total_rows"] == stats["events"]["scoring_events"] + stats["events"]["excluded_events"]
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json written")
print("OK files:", len(os.listdir(ATT)), "att /", len(os.listdir(DEL)), "del")
