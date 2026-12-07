#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037488291843894 计算承运商准时率（棉朵BloomBaby 2026-10 承运商准时率月度核算）。

维度宇宙与同波 T2（7709037456608612159）一致：6承运商×5线路×3品类×4发货仓。
口径：剔除承运商不可控异常（天气/交通管制）保留举证链；按承运商×线路×品类
核算准时率、SLA达标率、逾期时长分布与异常归因；承运商级考核分档+整改建议。
"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
import random
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037488291843894"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PERIOD = "2026-10"                       # 核算月份：按揽收时间归属
CUTOFF = date(2026, 11, 5)               # 数据截止/未签收判定日
# 考核分档阈值（准时率, SLA达标率）
GRADE_LINES = {"A-优秀": (0.9700, 0.9500), "B-良好": (0.9500, 0.9300),
               "C-合格": (0.9300, 0.9000)}
LOSS_RED, DMG_RED = 2, 4                 # 重大异常覆盖线：遗失≥2 或 破损≥4 → 封顶C档
# 逾期时段分档界（小时）
BUCKET_EDGES = [12, 24, 48]
BUCKET_NAMES = ["准时", "0-12h", "12-24h", "24-48h", "48h+", "未签收"]  # 48h+ 避开 COUNTIFS 判据 ">" 前缀歧义
ATTR_CATS = ["无异常", "承运商责任", "发货方责任", "客户责任", "逆向专线", "不可控"]
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def dt(s): return datetime.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def xl_round1(x):
    return float(D(x).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))

# ============ 维度主数据（与同波 T2 承运商整改计划题同一宇宙） ============
# 承运商：code, 名称, 类型
CARRIERS = [
    ("C01", "燕达速运", "干线零担"),
    ("C02", "顺捷物流", "合同物流"),
    ("C03", "恒信快运", "区域快运"),
    ("C04", "瑞丰配送", "区域配送"),
    ("C05", "通达联运", "多式联运"),
    ("C06", "迅捷货运", "仓配一体"),
]
CAR_BY_CODE = {c[0]: c for c in CARRIERS}
CAR_CODES = [c[0] for c in CARRIERS]
# 线路：code, 名称, 发货仓代码, 基准时效小时
ROUTES = [
    ("RT01", "华东仓→华北大区", "WH-EC", 72),
    ("RT02", "华东仓→华南大区", "WH-EC", 72),
    ("RT03", "华南仓→西北大区", "WH-SC", 120),
    ("RT04", "华北仓→西南大区", "WH-NC", 96),
    ("RT05", "西南仓→华东大区", "WH-SW", 96),
]
RT_BY_CODE = {r[0]: r for r in ROUTES}
RT_CODES = [r[0] for r in ROUTES]
# 仓库：code, 名称
WAREHOUSES = [
    ("WH-EC", "华东仓"), ("WH-SC", "华南仓"),
    ("WH-NC", "华北仓"), ("WH-SW", "西南仓"),
]
WH_BY_CODE = {w[0]: w for w in WAREHOUSES}
WH_CODES = [w[0] for w in WAREHOUSES]
# 品类：code, 名称
CATEGORIES = [
    ("CAT-HEAVY", "奶粉纸尿裤重货"),
    ("CAT-AMB", "常温标品"),
    ("CAT-COLD", "冷链辅食"),
]
CAT_BY_CODE = {c[0]: c for c in CATEGORIES}
CAT_CODES = [c[0] for c in CATEGORIES]
# SLA档位：code, 名称, 承诺时效偏移小时（相对线路基准）
SLAS = [
    ("SLA-STD", "标准时效", 0),
    ("SLA-EXP", "加急时效", -24),
    ("SLA-COLD", "冷链时效", 12),
]
SLA_BY_CODE = {s[0]: s for s in SLAS}
SLA_NAMES = {s[0]: s[1] for s in SLAS}

# ============ 异常代码 → 归因规则（附件04/交付物共用同一事实源） ============
# code, 描述, 归因类别, 剔除细分(仅不可控), 举证要点
EXC_CODES = [
    ("E00", "无异常事件", "无异常", "—", "—"),
    ("WX01", "暴雨洪涝天气延误", "不可控", "天气", "气象部门预警信息+承运商异常报备记录"),
    ("TR01", "交通管制道路封闭", "不可控", "交通管制", "交通管理部门管制通告+绕行轨迹证明"),
    ("CT01", "分拣中心操作积压", "承运商责任", "—", "分拣中心监控记录+交接单"),
    ("CT02", "干线运输计划延误", "承运商责任", "—", "干线排班表+在途GPS轨迹"),
    ("CT03", "车辆故障途中趴窝", "承运商责任", "—", "故障报备记录+维修工单"),
    ("CT04", "派送端多次尝试失败", "承运商责任", "—", "派送记录+客户沟通记录"),
    ("CT05", "运输途中包装破损", "承运商责任", "—", "破损照片+开箱验收记录"),
    ("LS01", "运单确认遗失", "承运商责任", "—", "货物查找记录+赔付登记"),
    ("SH01", "发货仓晚间交接", "发货方责任", "—", "出库时间戳+交接签收单"),
    ("SH02", "出库单证预约异常", "发货方责任", "—", "预约记录+单证流转记录"),
    ("CU01", "收货地址信息不清", "客户责任", "—", "客服沟通录音+地址核实记录"),
    ("CU02", "客户拒收或要求改约", "客户责任", "—", "客服工单+改约凭证"),
    ("CU03", "签收人联系不上", "客户责任", "—", "派送尝试记录+二次派送凭证"),
    ("LR01", "逆向退货干线延误", "逆向专线", "—", "逆向运单轨迹+退货预约记录"),
    ("LR02", "逆向包裹运输破损", "逆向专线", "—", "逆向破损照片+退货签收记录"),
]
EXC_BY_CODE = {e[0]: e for e in EXC_CODES}
CODE2ATTR = {e[0]: e[2] for e in EXC_CODES}
UNCTRL_CODES = ["WX01", "TR01"]
FORWARD_FAULT = ["SH01", "SH02", "CU01", "CU02", "CU03"]
REVERSE_FAULT = ["LR01", "LR02"]
FAULT_ON_TIME_POOL = ["CT04", "CT05"]                     # 准时但有责任异常（拉开准时率/SLA差）；LR码仅逆向单
FAULT_LATE_POOL = ["CT01", "CT02", "CT03", "CT04", "CT05"]
UNSIGNED_CODES = {"C05": ["LS01", "LS01", "LS01"],        # 每承运商未签收单的异常代码序列
                  "C04": ["LS01", "CT02"],
                  "C06": ["CT04"],
                  "C01": ["CT02"], "C02": ["CT04"], "C03": ["CT02"]}

# ============ 承运商绩效画像（on-time概率基数/异常率/不可控占比/样本量权重） ============
# ot=签收准时概率基数 exc=异常事件概率 unctrl=不可控异常占运单比例(unsigned另计)
# vol=相对月承运量权重（影响每组合样本量）
CAR_PROF = {
    "C01": dict(ot=0.918, exc=0.070, unctrl=0.030, vol=1.25),
    "C02": dict(ot=0.958, exc=0.070, unctrl=0.025, vol=0.94),
    "C03": dict(ot=0.905, exc=0.160, unctrl=0.035, vol=1.07),
    "C04": dict(ot=0.885, exc=0.190, unctrl=0.040, vol=0.80),
    "C05": dict(ot=0.898, exc=0.230, unctrl=0.045, vol=1.41),
    "C06": dict(ot=0.945, exc=0.0, unctrl=0.030, vol=0.64),
}
RT_OT_ADJ = {"RT01": 0.003, "RT02": 0.002, "RT03": -0.006, "RT04": -0.004, "RT05": -0.002}
CAT_OT_ADJ = {"CAT-HEAVY": -0.008, "CAT-AMB": 0.004, "CAT-COLD": -0.005}

# ============ 运单生成 ============
# 每组合（承运商×线路×品类）样本量 = 基准7 + 量权重抖动0~2
CELLS = [(c, r, k) for c in CAR_CODES for r in RT_CODES for k in CAT_CODES]
assert len(CELLS) == 90
SHIPMENTS = []
_serial = 0
for ci, (car, rt, cat) in enumerate(CELLS):
    prof = CAR_PROF[car]
    vol_n = int(round(7 + (prof["vol"] - 1.0) * 4))       # 5~11
    n_cell = vol_n + ((ci * 5 + RT_CODES.index(rt) * 3 + CAT_CODES.index(cat)) % 3)
    rng = random.Random(20261000 + ci * 131 + 7)
    cell_ot = min(0.995, max(0.80, prof["ot"] + RT_OT_ADJ[rt] + CAT_OT_ADJ[cat]))
    # 不可控异常占逾期单比例：使全网不可控占比≈prof.unctrl
    p_late_cell = 1 - cell_ot
    p_unctrl = min(0.60, prof["unctrl"] / max(p_late_cell, 0.01))
    # 该单元格的未签收名额：从承运商配额里按顺序消耗
    wh_code = RT_BY_CODE[rt][2]
    wh_name = WH_BY_CODE[wh_code][1]
    rt_name = RT_BY_CODE[rt][1]
    cat_name = CAT_BY_CODE[cat][1]
    base_hours = RT_BY_CODE[rt][3]
    # SLA档位：冷链辅食→冷链时效；重货→标准时效；常温标品→80%标准/20%加急
    for j in range(n_cell):
        _serial += 1
        seq = _serial
        if cat == "CAT-COLD":
            sla = "SLA-COLD"
        elif cat == "CAT-HEAVY":
            sla = "SLA-STD"
        else:
            sla = "SLA-EXP" if rng.random() < 0.20 else "SLA-STD"
        sla_off = SLA_BY_CODE[sla][2]
        promised_h = base_hours + sla_off
        # 揽收时间：10月1-30日 08:00-19:00；未签收集中在月末
        day = rng.randint(1, 30)
        hour = rng.randint(8, 18)
        pickup = datetime(2026, 10, day, hour, rng.choice([0, 15, 30, 45]))
        # 退货逆向标记 ~9%
        ret = 1 if rng.random() < 0.09 else 0
        # 天气/交通标记（独立环境标记，不等于归因）
        wx = 1 if rng.random() < 0.12 else 0
        tr = 1 if rng.random() < 0.07 else 0
        # 结果判定
        is_late = rng.random() >= cell_ot
        exc = "E00"
        if is_late:
            r_exc = rng.random()
            if r_exc < p_unctrl:
                exc = "WX01" if rng.random() < 0.55 else "TR01"
                wx = 1 if exc == "WX01" else wx
                tr = 1 if exc == "TR01" else tr
            elif r_exc < p_unctrl + 0.52:
                # 承运商责任异常；逆向单偏向逆向专线代码
                if ret and rng.random() < 0.30:
                    exc = "LR01" if rng.random() < 0.6 else "LR02"
                else:
                    exc = rng.choice(FAULT_LATE_POOL)
            elif r_exc < p_unctrl + 0.78:
                exc = rng.choice(FORWARD_FAULT)
            else:
                exc = "E00"                      # 纯逾期无异常编码
        else:
            # 准时但小概率有责任异常（拉开准时率与SLA差）
            if rng.random() < prof["exc"] * 0.30:
                if ret and rng.random() < 0.30:
                    exc = "LR01" if rng.random() < 0.5 else "LR02"
                else:
                    exc = rng.choice(FAULT_ON_TIME_POOL)
        # 逾期/提前小时（签收单）：|d|>=1 且距分档界>=0.5
        delay_h = None
        if not is_late:
            delay_h = -round(rng.uniform(1.0, 72.0), 1)
        else:
            rb = rng.random()
            if rb < 0.34:
                delay_h = round(rng.uniform(1.0, 11.5), 1)
            elif rb < 0.64:
                delay_h = round(rng.uniform(12.5, 23.5), 1)
            elif rb < 0.86:
                delay_h = round(rng.uniform(24.5, 47.5), 1)
            else:
                delay_h = round(rng.uniform(48.5, 120.0), 1)
        promised = pickup + timedelta(hours=promised_h)
        if is_late and exc in UNCTRL_CODES:
            pass                                     # 不可控异常必为逾期（已由is_late保证）
        # 未签收单：由承运商配额指定（在生成后统一回填）
        SHIPMENTS.append(dict(
            seq=seq, id=f"WB202610{seq:05d}", carrier=car, wh=wh_code, route=rt,
            cat=cat, sla=sla, sla_name=SLA_NAMES[sla], ret=ret,
            pickup=pickup, promised=promised, actual=None, sign=0,
            exc=exc, wx=wx, tr=tr, delay_h=delay_h, is_late=is_late,
            cell=(car, rt, cat)))
# ---- 未签收回填：每承运商按配额指定运单转为未签收 ----
# 优先选已判逾期且非不可控的单（最贴近"在途未签"），不足再放宽；不可控单最后才动
for car in CAR_CODES:
    quota = UNSIGNED_CODES.get(car, [])
    if not quota:
        continue
    cands = [s for s in SHIPMENTS if s["carrier"] == car]

    def _grp(s):
        unctrl = CODE2ATTR[s["exc"]] == "不可控"
        if s["is_late"] and not unctrl:
            return 0                       # 已逾期且可归责：最像未签场景
        if s["is_late"]:
            return 1                       # 不可控逾期：次选（会减少剔除数）
        if not unctrl:
            return 2                       # 准时单：最后手段
        return 3
    cands.sort(key=lambda s: (_grp(s), -s["pickup"].timestamp()))
    need = len(quota)
    picked = cands[:need]
    assert len(picked) == need, (car, need, len(cands))
    for s, code in zip(picked, quota):
        s["exc"] = code
        s["unsigned"] = True
# ---- 逆向专线异常补齐：保证「逆向专线」归因类别非空 ----
# (a) 指标中性改写：已逾期且非不可控的逆向单，ot/sla/eff 均不变，仅归因/异常码变化
# (b) 限额内改写：个别承运商 sla 余量充足，将 exc=E00 的准时逆向单改写为 LR 码（该承运商 sla 恰减 1 单）
LR_NEUTRAL = {"C01": "LR02", "C03": "LR01", "C05": "LR02"}   # 候选=ret&is_late&非不可控&未签收位外
LR_ONTIME = {"C02": ["LR01", "LR02"], "C04": ["LR01"],
             "C05": ["LR01", "LR01"], "C06": ["LR02"]}       # 候选=ret&准时&exc=E00
for car, code in LR_NEUTRAL.items():
    cands = [s for s in SHIPMENTS if s["carrier"] == car and s["ret"] == 1
             and s["is_late"] and not s.get("unsigned")
             and s["exc"] not in UNCTRL_CODES and s["exc"] not in REVERSE_FAULT]
    cands.sort(key=lambda s: s["id"])
    assert cands, (car, "LR_NEUTRAL 无候选")
    cands[0]["exc"] = code
for car, codes in LR_ONTIME.items():
    cands = [s for s in SHIPMENTS if s["carrier"] == car and s["ret"] == 1
             and not s["is_late"] and not s.get("unsigned") and s["exc"] == "E00"]
    cands.sort(key=lambda s: s["id"])
    assert len(cands) >= len(codes), (car, len(cands), len(codes))
    for s, code in zip(cands, codes):
        s["exc"] = code
# ---- 统一口径：sign==0 表示未签收（actual=None）；其余 sign=1 且 actual 有值 ----
for s in SHIPMENTS:
    if "unsigned" in s:
        s["sign"] = 0
        s["actual"] = None
        s["delay_h"] = None
    else:
        s["sign"] = 1
        s["actual"] = s["promised"] + timedelta(hours=s["delay_h"])
        # 由实际时间反推 delay_h 口径（签收单），与公式路径一致
        s["delay_h"] = (s["actual"] - s["promised"]).total_seconds() / 3600.0
# ============ 派生指标（Python 侧，供断言/统计/公式期望值） ============
def attr_of(s): return CODE2ATTR[s["exc"]]
def eff_of(s): return 0 if attr_of(s) == "不可控" else 1
def ot_of(s): return 1 if (s["sign"] == 1 and s["actual"] <= s["promised"]) else 0
def sla_of(s):
    return 1 if (ot_of(s) == 1 and attr_of(s) not in ("承运商责任", "逆向专线")) else 0
def bucket_of(s):
    if s["sign"] == 0:
        return "未签收"
    d = s["delay_h"]
    if d <= 0:
        return "准时"
    for edge, name in zip(BUCKET_EDGES, ["0-12h", "12-24h", "24-48h", ">48h"]):
        if d <= edge:
            return name
    return "48h+"
for s in SHIPMENTS:
    s["attr"] = attr_of(s)
    s["eff"] = eff_of(s)
    s["ot"] = ot_of(s)
    s["sla_ok"] = sla_of(s)
    s["bucket"] = bucket_of(s)

N = len(SHIPMENTS)
assert N == sum(1 for _ in SHIPMENTS)
# ---- 断言：计数闭合 ----
cell_counts = Counter(s["cell"] for s in SHIPMENTS)
assert len(cell_counts) == 90 and all(v >= 5 for v in cell_counts.values())
car_counts = Counter(s["carrier"] for s in SHIPMENTS)
assert set(car_counts) == set(CAR_CODES)
rt_counts = Counter(s["route"] for s in SHIPMENTS)
cat_counts = Counter(s["cat"] for s in SHIPMENTS)
wh_counts = Counter(s["wh"] for s in SHIPMENTS)
unsigned_cnt = sum(1 for s in SHIPMENTS if s["sign"] == 0)
excluded_cnt = sum(1 for s in SHIPMENTS if s["eff"] == 0)
# ---- 断言：边界安全（逾期小时距分档界>=0.5；签收单|delay|>=1） ----
for s in SHIPMENTS:
    if s["sign"] == 1:
        d = s["delay_h"]
        assert abs(d) >= 0.9, (s["id"], d)
        for b in BUCKET_EDGES:
            assert abs(d - b) >= 0.4, (s["id"], d, b)
        # ROUND_HALF_UP 到0.1的安全边界：小数第二位非临界
        assert abs(d * 10 - round(d * 10)) < 1e-6, (s["id"], d)
# ---- 断言：不可控异常全部为逾期且已剔除 ----
for s in SHIPMENTS:
    if s["attr"] == "不可控":
        assert s["exc"] in UNCTRL_CODES and s["is_late"], s["id"]
        assert s["eff"] == 0
# ---- 断言：未签收单均为承运商责任且在有效口径 ----
for s in SHIPMENTS:
    if s["sign"] == 0:
        assert s["attr"] == "承运商责任" and s["eff"] == 1 and s["bucket"] == "未签收"
# ---- 汇总指标 ----
def agg(rows):
    tot = len(rows)
    exc = sum(1 for s in rows if s["eff"] == 0)
    eff = tot - exc
    ot = sum(s["ot"] for s in rows if s["eff"] == 1)
    sla = sum(s["sla_ok"] for s in rows if s["eff"] == 1)
    return dict(total=tot, excluded=exc, effective=eff, ontime=ot, sla_ok=sla,
                ot_rate=(ot / eff if eff else 0.0), sla_rate=(sla / eff if eff else 0.0))
OVERALL = agg(SHIPMENTS)
CELL_METRICS = {cell: agg([s for s in SHIPMENTS if s["cell"] == cell]) for cell in CELLS}
CAR_METRICS = {c: agg([s for s in SHIPMENTS if s["carrier"] == c]) for c in CAR_CODES}
# ---- 承运商级档位与结论（Python 侧，与交付物公式同口径） ----
def grade_of(m):
    base = "D-不合格"
    for g in ("A-优秀", "B-良好", "C-合格"):
        if m["ot_rate"] >= GRADE_LINES[g][0] and m["sla_rate"] >= GRADE_LINES[g][1]:
            base = g
            break
    loss = sum(1 for s in SHIPMENTS if s["carrier"] == m["carrier"] and s["exc"] == "LS01")
    dmg = sum(1 for s in SHIPMENTS if s["carrier"] == m["carrier"] and s["exc"] in ("CT05", "LR02"))
    m["loss"], m["dmg"] = loss, dmg
    m["grade_base"] = base
    if loss >= LOSS_RED or dmg >= DMG_RED:
        if base in ("A-优秀", "B-良好"):
            base = "C-合格"
    m["grade"] = base
    m["conclusion"] = {"A-优秀": "标杆激励", "B-良好": "正常考核",
                       "C-合格": "限期改进", "D-不合格": "专项整改"}[base]
for c in CAR_CODES:
    CAR_METRICS[c]["carrier"] = c
    grade_of(CAR_METRICS[c])
# ---- 断言：承运商级比率距分档线>=0.004 ----
for c in CAR_CODES:
    m = CAR_METRICS[c]
    for g, (lo, ls) in GRADE_LINES.items():
        assert abs(m["ot_rate"] - lo) > 0.004, (c, "ot", m["ot_rate"], lo)
        assert abs(m["sla_rate"] - ls) > 0.004, (c, "sla", m["sla_rate"], ls)
print("shipments=", N, "cells=90 carriers=6 routes=5 cats=3 wh=4")
print("unsigned=", unsigned_cnt, "excluded=", excluded_cnt, "effective=", OVERALL["effective"])
print("overall ot_rate=%.6f sla_rate=%.6f" % (OVERALL["ot_rate"], OVERALL["sla_rate"]))
print("carriers:")
for c in CAR_CODES:
    m = CAR_METRICS[c]
    print(" ", c, CAR_BY_CODE[c][1], "n=%d eff=%d ot=%.6f sla=%.6f grade=%s %s loss=%d dmg=%d"
          % (m["total"], m["effective"], m["ot_rate"], m["sla_rate"], m["grade"], m["conclusion"], m["loss"], m["dmg"]))
print("bucket dist:", dict(Counter(s["bucket"] for s in SHIPMENTS if s["eff"] == 1)))
print("attr dist:", dict(Counter(s["attr"] for s in SHIPMENTS)))

# ============ 公式与样式基础设施（沿用 P1 参考包同一实现） ============
TF = Font(bold=True, size=12, color="1F4E78")
HF = Font(bold=True, size=10, color="FFFFFF")
NF = Font(italic=True, size=9, color="595959")
HDR = PatternFill("solid", fgColor="D9E2F3")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG, HR1 = '0.00', '0.000000%', '#,##0', '0.000000', '0.0'

def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt:
        c.number_format = fmt
    if bold:
        c.font = HF if fill else Font(bold=True)
    if fill:
        c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center",
                            horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None,
                notes=None, start=4, title_merge=True):
    ws = wb.create_sheet(name)
    ws.cell(1, 1, title).font = TF
    if title_merge:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 30
    for i, row in enumerate(rows, start):
        for j, v in enumerate(row, 1):
            put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths:
        autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, start + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb, path):
    wb.save(path)
    if not CACHE:
        return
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
    for (s, coord), v in CACHE.items():
        byfile.setdefault(sm[s], {})[coord] = v
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals:
                continue
            v = vals[c.attrib["r"]]
            if isinstance(v, str):
                c.attrib["t"] = "str"
            else:
                c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None:
                ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v, str) else repr(float(v))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items():
            z.writestr(n, v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self, rows):
        self.rows = rows
        self.flat = [v for row in rows for v in row]

def flatten(value):
    if isinstance(value, XRange):
        return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value:
            out.extend(flatten(item))
        return out
    return [value]

def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))

def xcountif(rng, criteria):
    return sum(1 for value in flatten(rng) if value == criteria)

def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]
    criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0]))
               if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))

def xsumif(rng, criteria, sumrng):
    values = flatten(rng)
    sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)

def xsumifs(*args):
    sumrng = flatten(args[0])
    ranges = [flatten(x) for x in args[1::2]]
    criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng))
                if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)

def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key:
            return row[int(col_index) - 1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")

def excel_text(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)) and float(value).is_integer():
        return str(int(value))
    return str(value)

def split_concat(expr):
    parts = []
    depth = 0
    in_string = False
    start = 0
    i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"':
                i += 2
                continue
            in_string = not in_string
        elif not in_string:
            if ch == '(':
                depth += 1
            elif ch == ')':
                depth -= 1
            elif ch == '&' and depth == 0:
                parts.append(expr[start:i])
                start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts

def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip()
    parts = split_concat(expr)
    if len(parts) > 1:
        return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet))
                       for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)

def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match):
        literals.append(match.group(0))
        return f'__L{len(literals) - 1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = (r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|"
               r"(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?")
    def ref(match):
        sheet = match.group(1)
        first = (match.group(2) or match.group(4)).replace('$', '')
        last = match.group(3) or match.group(5)
        if last:
            return f'CELL({sheet!r},{first!r},{last.replace("$", "")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr)
    expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals):
        expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title
        key = (sheet, address)
        if key in cache:
            return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack:
                raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet)
            cache[key] = value
            return value
        if isinstance(raw, (date, datetime)):
            return float(to_excel(raw))
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row]
                           for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]
        mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no,
           'IFERROR': lambda value, fallback: value,
           'AND': lambda *args: all(flatten(args)),
           'OR': lambda *args: any(flatten(args)),
           'ROUND': xl_round,
           'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0),
           'COUNTIF': xcountif, 'COUNTIFS': xcountifs,
           'SUMIF': xsumif, 'SUMIFS': xsumifs,
           'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)),
           'MAX': lambda *args: max(flatten(args)),
           'STDEV_S': stdev_s, 'ABS': abs, 'VLOOKUP': xvlookup,
           'LEN': lambda value: len(excel_text(value))}
    return eval(expr, {'__builtins__': {}}, env)

def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row
                if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (
        sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}
    errors = []
    max_error = 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet)
        expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected:
                errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected))
        max_error = max(max_error, diff)
        if diff > 1e-7:
            errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

# ============ 附件01：核算任务书与口径规则 ============
wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "核算任务书", f"{ENTITY} · 承运商准时率月度核算任务书",
    ["项目", "内容"], [
     ["核算主体", f"{COMPANY}（品牌：{ENTITY}）物流履约条线"],
     ["核算对象", "6家承运商 × 5条核心线路 × 3类配送产品 × 4个发货仓的2026-10月运单"],
     ["核算期间", "2026-10-01至2026-10-31，按揽收时间归属月份；数据截止2026-11-05"],
     ["剔除规则", "承运商不可控异常（天气WX01/交通管制TR01）凭举证链从有效口径剔除，原始记录保留"],
     ["核算输出", "承运商准时率、SLA达标率、逾期时长分布、异常归因、绩效考核分档与整改建议"],
     ["复算约束", "全部指标可由附件02-05与运单明细唯一复算；分项合计=合计，勾稽差=0"],
     ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"]],
    [26, 110])
sheet_table(wb, "口径规则", f"{ENTITY} · 准时率核算口径规则", ["口径项", "规则", "说明"], [
    ["有效口径", "归因类别=不可控（WX01/TR01）的运单不计入分母", "剔除须保留举证链：气象/交通官方证明+承运商异常报备记录"],
    ["准时判定", "已签收且实际签收时间≤承诺送达时间", "未签收运单准时判0，单列「未签收」时段"],
    ["SLA达标判定", "准时=1 且 归因类别∉{承运商责任,逆向专线}", "发货方/客户责任不影响承运商SLA判定但计入归因"],
    ["逾期时长", "签收时差=实际签收-承诺送达（小时，负值为提前）", "未签收无签收时差，归入「未签收」档"],
    ["时段分档", "准时/0-12h/12-24h/24-48h/48h+/未签收", "分档界12/24/48小时，界值归属下档"],
    ["异常归因", "异常代码→归因类别映射见附件04", "六类归因互斥：无异常/承运商责任/发货方责任/客户责任/逆向专线/不可控"],
    ["考核分档", "准时率与SLA达标率双指标分档，红线覆盖见附件05", "A/B/C/D四档+遗失≥2或破损≥4封顶C档"],
    ["精度口径", "比率保留6位小数（百分比）；计数为整数", "Decimal+ROUND_HALF_UP；除法分母为0按0处理"],
    ["勾稽要求", "承运商合计=全网合计；线路/品类交叉合计=承运商合计", "所有勾稽差必须为0"]],
    [16, 56, 76])
sheet_table(wb, "核算流程", f"{ENTITY} · 月度核算流程", ["步骤", "内容", "产出/校验"], [
    ["1", "导入运单明细台账（附件03），按承运商×线路×品类×发货仓分组", "90个核算组合"],
    ["2", "标注异常归因（附件04映射）与有效口径（剔除不可控）", "归因六类互斥"],
    ["3", "逐单判定准时/SLA/逾期时长与时段分档", "签收口径一致"],
    ["4", "承运商×线路×品类核算准时率/SLA达标率", "90行核算明细"],
    ["5", "汇总逾期时长分布与异常归因矩阵", "6档×6承运商、6归因×6承运商"],
    ["6", "承运商级考核分档+红线覆盖+整改建议", "6行绩效考核表"],
    ["7", "全量勾稽校验（合计=分项合计，差=0）", "统计与核验页"]],
    [8, 76, 40])
wb.save(os.path.join(ATT, "附件01_核算任务书与口径规则.xlsx"))

# 附件02：承运商线路品类主数据
wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "承运商主数据", f"{ENTITY} · 承运商主数据", ["承运商代码", "承运商名称", "承运商类型", "合作状态", "月度承运量权重"],
    [[c[0], c[1], c[2], "在运合作", CAR_PROF[c[0]]["vol"]] for c in CARRIERS],
    [14, 16, 14, 12, 18])
sheet_table(wb, "线路主数据", f"{ENTITY} · 核心线路主数据", ["线路代码", "线路名称", "发货仓代码", "发货仓名称", "目的大区", "基准时效小时"],
    [[r[0], r[1], r[2], WH_BY_CODE[r[2]][1], r[1].split("→")[1], r[3]] for r in ROUTES],
    [12, 22, 12, 12, 12, 14])
sheet_table(wb, "发货仓主数据", f"{ENTITY} · 发货仓主数据", ["仓库代码", "仓库名称", "所在区域"],
    [[w[0], w[1], {"WH-EC": "华东", "WH-SC": "华南", "WH-NC": "华北", "WH-SW": "西南"}[w[0]]] for w in WAREHOUSES],
    [12, 12, 12])
sheet_table(wb, "品类主数据", f"{ENTITY} · 配送产品品类主数据", ["品类代码", "品类名称", "温层要求", "典型商品"],
    [["CAT-HEAVY", "奶粉纸尿裤重货", "常温", "婴幼儿奶粉/纸尿裤整箱"],
     ["CAT-AMB", "常温标品", "常温", "婴儿湿巾/洗护/辅食米粉"],
     ["CAT-COLD", "冷链辅食", "2-8℃冷链", "鲜奶/果泥/肉泥辅食"]],
    [12, 16, 12, 34])
sheet_table(wb, "SLA档位主数据", f"{ENTITY} · SLA档位主数据", ["SLA档位代码", "SLA档位名称", "时效定义", "时效偏移小时", "适用品类"],
    [["SLA-STD", "标准时效", "承诺送达=揽收+线路基准时效", 0, "奶粉纸尿裤重货/常温标品默认"],
     ["SLA-EXP", "加急时效", "承诺送达=揽收+基准时效-24小时", -24, "常温标品加急单"],
     ["SLA-COLD", "冷链时效", "承诺送达=揽收+基准时效+12小时", 12, "冷链辅食全量"]],
    [14, 14, 44, 14, 30])
wb.save(os.path.join(ATT, "附件02_承运商线路品类主数据.xlsx"))

# 附件03：运单明细台账（原始字段，不含任何核算结果列）
SKU_MAP = {"CAT-HEAVY": ["SKU-NP1001", "SKU-DP1002", "SKU-NP1003", "SKU-DP1004"],
           "CAT-AMB": ["SKU-WP2001", "SKU-WP2002", "SKU-WP2003"],
           "CAT-COLD": ["SKU-RF3001", "SKU-RF3002"]}
wb = openpyxl.Workbook()
wb.remove(wb.active)
rows = []
for s in sorted(SHIPMENTS, key=lambda x: x["seq"]):
    rows.append([s["seq"], s["id"], s["carrier"], s["route"], s["cat"], s["wh"],
                 SKU_MAP[s["cat"]][s["seq"] % len(SKU_MAP[s["cat"]])], s["sla"],
                 s["pickup"], s["promised"], s["actual"], s["sign"], s["ret"],
                 s["wx"], s["tr"], s["exc"]])
sheet_table(wb, "运单明细", f"{ENTITY} · 2026-10承运商运单明细台账",
    ["序号", "运单号", "承运商代码", "线路代码", "品类代码", "发货仓代码", "SKU编码", "SLA档位",
     "揽收时间", "承诺送达时间", "实际签收时间", "签收标记", "退货逆向标记", "天气管制标记", "交通管制标记", "异常代码"],
    rows, [8, 16, 12, 10, 12, 12, 12, 10, 18, 18, 18, 10, 12, 12, 12, 10],
    {9: "yyyy-mm-dd hh:mm", 10: "yyyy-mm-dd hh:mm", 11: "yyyy-mm-dd hh:mm",
     12: INT, 13: INT, 14: INT, 15: INT},
    ["运单按揽收时间归属2026-10；实际签收时间为空表示截至数据截止日未签收；"
     "签收标记=0即未签收；退货逆向标记=1为退货逆向单；天气/交通管制标记为环境标记不直接等于归因；"
     "异常代码口径见附件04；本表不含任何核算结果列。"])
sheet_table(wb, "字段口径", f"{ENTITY} · 运单明细字段口径", ["字段", "口径", "说明"], [
    ["运单号", "WB+年月+5位流水", "全局唯一"],
    ["承运商/线路/品类/仓库/SLA", "代码见附件02主数据", "核算分组维度"],
    ["揽收时间", "承运商揽收运单时间，精确到分钟", "归属月份口径"],
    ["承诺送达时间", "揽收时间+SLA档位对应时效", "由承运商按SLA协议给出"],
    ["实际签收时间", "收货方签收时间；未签收为空", "与承诺送达比较判定准时"],
    ["签收标记", "1=已签收，0=未签收", "未签收计入有效口径但准时/SLA判0"],
    ["退货逆向标记", "1=退货逆向单", "逆向异常代码LR01/LR02仅适用该类单"],
    ["天气/交通管制标记", "1=该时段存在天气/交通管制", "环境标记，归因以异常代码为准"],
    ["异常代码", "E00无异常；WX01/TR01不可控；CT/LS承运商；SH发货方；CU客户；LR逆向", "映射见附件04"]],
    [16, 44, 60])
wb.save(os.path.join(ATT, "附件03_运单明细台账.xlsx"))

# 附件04：异常代码与举证规则
wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "异常代码字典", f"{ENTITY} · 异常代码与归因举证规则",
    ["异常代码", "异常描述", "归因类别", "剔除/适用说明", "举证要点"],
    [list(e) for e in EXC_CODES], [10, 24, 12, 18, 52],
    None, ["归因类别六类互斥；不可控类须「官方证明+承运商报备」双要件方可剔除；"
           "逆向专线代码仅适用于退货逆向标记=1的运单。"])
sheet_table(wb, "归因与举证说明", f"{ENTITY} · 归因规则与举证链说明", ["项目", "规则", "说明"], [
    ["归因映射", "异常代码→归因类别为唯一事实源", "本表与核算报告口径表一致"],
    ["不可控剔除", "WX01/TR01且举证链完整→有效口径剔除", "剔除不等于免责：保留原始记录与举证材料备查"],
    ["举证链要件", "气象部门预警/交通管理部门管制通告+承运商异常报备记录", "缺一则不得剔除，计入承运商考核"],
    ["逆向专线", "LR01/LR02仅退货逆向单；SLA判定视同承运商责任", "逆向时效风险单独归因，不混入正向延误"],
    ["遗失与破损", "LS01遗失、CT05/LR02破损计入承运商重大异常", "触发考核红线覆盖规则见附件05"],
    ["客户/发货方责任", "CU/SH类不影响承运商准时率分母", "计入归因分析但不拉低承运商SLA达标率"]],
    [14, 52, 56])
wb.save(os.path.join(ATT, "附件04_异常代码与举证规则.xlsx"))

# 附件05：SLA协议与考核规则
wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "SLA档位协议", f"{ENTITY} · SLA档位协议条款", ["SLA档位", "承诺时效规则", "赔付/考核说明"],
    [["SLA-STD", "承诺送达=揽收时间+线路基准时效", "标准档，超时按逾期时长分档记录"],
     ["SLA-EXP", "承诺送达=揽收时间+基准时效-24小时", "加急档，时效要求更高"],
     ["SLA-COLD", "承诺送达=揽收时间+基准时效+12小时", "冷链档，全程2-8℃温控，温控断链按CT类异常"],
     ["时效基准", "各线路基准时效见附件02线路主数据", "实际签收≤承诺送达即准时"]],
    [12, 52, 52])
sheet_table(wb, "时段分档定义", f"{ENTITY} · 逾期时长分档定义", ["时段分档", "界定", "统计口径"],
    [["准时", "签收时差≤0", "实际签收≤承诺送达"],
     ["0-12h", "0<签收时差≤12小时", "轻度逾期"],
     ["12-24h", "12<签收时差≤24小时", "中度逾期"],
     ["24-48h", "24<签收时差≤48小时", "重度逾期"],
     ["48h+", "签收时差>48小时", "严重逾期"],
     ["未签收", "截至数据截止日未签收", "单列统计，不参与时长分档"]],
    [12, 30, 40])
sheet_table(wb, "考核分档矩阵", f"{ENTITY} · 承运商绩效考核分档矩阵", ["考核档位", "准时率下限", "SLA达标率下限", "档位结论", "处置动作"],
    [["A-优秀", ">=97.00%", ">=95.00%", "标杆激励", "纳入优先派单名单，季度评优"],
     ["B-良好", ">=95.00%", ">=93.00%", "正常考核", "常规月度考核，保持服务"],
     ["C-合格", ">=93.00%", ">=90.00%", "限期改进", "出具整改要求，30日内复测"],
     ["D-不合格", "其余", "其余", "专项整改", "专项整改组介入，货量调整评估"],
     ["红线覆盖", "遗失≥2单 或 破损≥4单", "—", "封顶C档", "A/B档强制降为C档并触发专项核查"]],
    [12, 22, 20, 12, 40])
sheet_table(wb, "整改建议规则", f"{ENTITY} · 整改建议输出规则", ["考核结论", "整改方向", "责任岗位", "时限", "升级措施"],
    [["标杆激励", "保持现有服务水平，沉淀作业标准", "承运商客户经理", "季度复盘", "无"],
     ["正常考核", "常规跟踪，关注时段分布变化", "物流履约专员", "下月例会", "连续两月下滑转C档流程"],
     ["限期改进", "针对短板线路/品类出具整改清单，30日复测", "承运商运营对接人", "30日", "逾期未改进升级专项核查"],
     ["专项整改", "专项整改组进驻，冻结新增货量，根因整改", "承运商管理经理", "15日首报", "整改不通过启动备选承运商切换评估"]],
    [12, 44, 20, 14, 40])
wb.save(os.path.join(ATT, "附件05_SLA协议与考核规则.xlsx"))
print("attachments done:", sorted(os.listdir(ATT)))

# ============ 整改建议文本（按各承运商实测短板生成，写入考核表/建议清单） ============
SUGGESTIONS, SUG_OWNERS, SUG_DEADLINES = {}, {}, {}
for c in CAR_CODES:
    m = CAR_METRICS[c]
    name = CAR_BY_CODE[c][1]
    ot_p, sla_p = m["ot_rate"] * 100, m["sla_rate"] * 100
    # 主要责任异常（有效口径，承运商责任+逆向专线）
    fault_cnt = Counter(s["exc"] for s in SHIPMENTS
                        if s["carrier"] == c and s["eff"] == 1
                        and CODE2ATTR[s["exc"]] in ("承运商责任", "逆向专线") and s["exc"] != "E00")
    fault_txt = "、".join(f"{EXC_BY_CODE[k][1]}×{n}" for k, n in fault_cnt.most_common(2)) or "无"
    # 短板线路/品类：准时率最低的线路
    rt_rates = []
    for rt in RT_CODES:
        sub = [s for s in SHIPMENTS if s["carrier"] == c and s["route"] == rt and s["eff"] == 1]
        if sub:
            rt_rates.append((sum(s["ot"] for s in sub) / len(sub), rt))
    worst_rt = min(rt_rates)[1] if rt_rates else "—"
    worst_rt_name = RT_BY_CODE[worst_rt][1] if worst_rt != "—" else "—"
    g = m["grade"]
    if g == "A-优秀":
        SUGGESTIONS[c] = (f"标杆激励：准时率{ot_p:.2f}%/SLA达标率{sla_p:.2f}%均居前列，"
                          f"主要异常为{fault_txt}；建议纳入优先派单名单并季度评优，沉淀作业标准。")
        SUG_OWNERS[c], SUG_DEADLINES[c] = "承运商客户经理", "季度复盘"
    elif g == "B-良好":
        SUGGESTIONS[c] = (f"正常考核：准时率{ot_p:.2f}%/SLA达标率{sla_p:.2f}%达B档；"
                          f"短板线路为{worst_rt_name}，主要异常{fault_txt}；建议跟踪线路时效波动，下月例会复核。")
        SUG_OWNERS[c], SUG_DEADLINES[c] = "物流履约专员", "下月例会"
    elif g == "C-合格":
        SUGGESTIONS[c] = (f"限期改进：SLA达标率{sla_p:.2f}%低于B档线93.00%，"
                          f"主要异常{fault_txt}，短板线路{worst_rt_name}；"
                          f"30日内提交线路×品类级整改方案并安排复测。")
        SUG_OWNERS[c], SUG_DEADLINES[c] = "承运商运营对接人", "30日内复测"
    else:
        SUGGESTIONS[c] = (f"专项整改：SLA达标率{sla_p:.2f}%低于合格线90.00%，"
                          f"遗失{m['loss']}单/破损{m['dmg']}单触发红线覆盖；"
                          f"主要异常{fault_txt}，短板线路{worst_rt_name}；"
                          f"冻结新增货量，专项整改组进驻，15日内首报整改进展。")
        SUG_OWNERS[c], SUG_DEADLINES[c] = "承运商管理经理", "15日首报"

# ---------- deliverable ----------
# ---- 主数据字典 / 核算口径：全部公式的唯一事实源 ----
wb = openpyxl.Workbook()
wb.remove(wb.active)

# == 核算结论总览（首张表；公式引用后建工作表，字符串引用不受创建顺序影响） ==
ws = wb.create_sheet("核算结论总览")
ws.cell(1, 1, f"{ENTITY} · 承运商准时率月度核算报告（2026-10）").font = TF
ws.merge_cells("A1:D1")
BG = "'运单核算底稿'"
KS = "'承运商绩效考核表'"
MX = "'核算明细'"
put(ws, 3, 1, "核算期间", bold=True); put(ws, 3, 2, PERIOD)
put(ws, 4, 1, "数据截止日", bold=True); put(ws, 4, 2, CUTOFF.isoformat())
put(ws, 5, 1, "运单总数", bold=True); put(ws, 5, 2, (f"=COUNTA({BG}!$B$4:$B$648)", N), fmt=INT)
put(ws, 6, 1, "剔除运单数（不可控）", bold=True); put(ws, 6, 2, (f"=COUNTIF({BG}!$V$4:$V$648,0)", OVERALL["excluded"]), fmt=INT)
put(ws, 7, 1, "有效运单数", bold=True); put(ws, 7, 2, (f"=COUNTIF({BG}!$V$4:$V$648,1)", OVERALL["effective"]), fmt=INT)
put(ws, 8, 1, "全网准时率", bold=True); put(ws, 8, 2, (f"=SUMIFS({BG}!$W$4:$W$648,{BG}!$V$4:$V$648,1)/MAX(B7,1)", OVERALL["ot_rate"]), fmt=PCT6)
put(ws, 9, 1, "全网SLA达标率", bold=True); put(ws, 9, 2, (f"=SUMIFS({BG}!$X$4:$X$648,{BG}!$V$4:$V$648,1)/MAX(B7,1)", OVERALL["sla_rate"]), fmt=PCT6)
put(ws, 10, 1, "未签收运单数", bold=True)
put(ws, 10, 2, (f"=COUNTIFS({BG}!$P$4:$P$648,0,{BG}!$V$4:$V$648,1)", unsigned_cnt), fmt=INT)
put(ws, 11, 1, "准时单数（有效口径）", bold=True)
put(ws, 11, 2, (f"=SUMIFS({BG}!$W$4:$W$648,{BG}!$V$4:$V$648,1)", OVERALL["ontime"]), fmt=INT)
put(ws, 12, 1, "SLA达标单数（有效口径）", bold=True)
put(ws, 12, 2, (f"=SUMIFS({BG}!$X$4:$X$648,{BG}!$V$4:$V$648,1)", OVERALL["sla_ok"]), fmt=INT)
for j, h in enumerate(["模块", "结果", "说明"], 1):
    put(ws, 14, j, h, bold=True, fill=HDR)
ws.row_dimensions[14].height = 20
CNT_GRADE = Counter(m["grade"] for m in CAR_METRICS.values())
BUCKET_EFF = Counter(s["bucket"] for s in SHIPMENTS if s["eff"] == 1)
TOTAL_LOSS = sum(m["loss"] for m in CAR_METRICS.values())
TOTAL_DMG = sum(m["dmg"] for m in CAR_METRICS.values())
overview_rows = [
    ["承运商考核数", (f"=COUNTA({KS}!$A$4:$A$9)", 6), "6家承运商全覆盖", INT],
    ["核算组合数（承运商×线路×品类）", (f"=COUNTA({MX}!$A$4:$A$93)", 90), "90个组合全覆盖", INT],
    ["考核档位-A优秀", (f'=COUNTIF({KS}!$N$4:$N$9,"A-优秀")', CNT_GRADE["A-优秀"]), "档位分布", INT],
    ["考核档位-B良好", (f'=COUNTIF({KS}!$N$4:$N$9,"B-良好")', CNT_GRADE["B-良好"]), "档位分布", INT],
    ["考核档位-C合格", (f'=COUNTIF({KS}!$N$4:$N$9,"C-合格")', CNT_GRADE["C-合格"]), "档位分布", INT],
    ["考核档位-D不合格", (f'=COUNTIF({KS}!$N$4:$N$9,"D-不合格")', CNT_GRADE["D-不合格"]), "档位分布", INT],
    ["未签收占有效比", (f"=B10/B7", unsigned_cnt / OVERALL["effective"]), "未签收/有效运单", PCT6],
    ["严重逾期48h+单数", (f'=COUNTIFS({BG}!$V$4:$V$648,1,{BG}!$Z$4:$Z$648,"48h+")', BUCKET_EFF["48h+"]), "有效口径时段分档", INT],
    ["遗失异常总数（LS01）", (f'=COUNTIF({BG}!$T$4:$T$648,"LS01")', TOTAL_LOSS), "全网遗失", INT],
    ["破损异常总数（CT05+LR02）", (f'=COUNTIF({BG}!$T$4:$T$648,"CT05")+COUNTIF({BG}!$T$4:$T$648,"LR02")', TOTAL_DMG), "全网破损", INT],
    ["不可控归因数", (f'=COUNTIF({BG}!$U$4:$U$648,"不可控")', OVERALL["excluded"]), "已剔除出有效口径", INT],
    ["发货方责任归因数", (f'=COUNTIF({BG}!$U$4:$U$648,"发货方责任")', sum(1 for s in SHIPMENTS if s["attr"] == "发货方责任")), "归因分析", INT],
    ["客户责任归因数", (f'=COUNTIF({BG}!$U$4:$U$648,"客户责任")', sum(1 for s in SHIPMENTS if s["attr"] == "客户责任")), "归因分析", INT],
]
for i, (name, fv, note, fmt) in enumerate(overview_rows, 15):
    put(ws, i, 1, name)
    put(ws, i, 2, fv, fmt=fmt)
    put(ws, i, 3, note)
autowidth(ws, [30, 18, 40])
wrap_all(ws, 1)
ws.freeze_panes = "A3"

# == 主数据字典 ==
ws = wb.create_sheet("主数据字典")
ws.cell(1, 1, f"{ENTITY} · 承运商准时率核算主数据字典").font = TF
ws.merge_cells("A1:E1")
for j, h in enumerate(["承运商代码", "承运商名称", "承运商类型"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for i, c in enumerate(CARRIERS):
    put(ws, 4 + i, 1, c[0]); put(ws, 4 + i, 2, c[1]); put(ws, 4 + i, 3, c[2])
for j, h in enumerate(["线路代码", "线路名称", "发货仓代码", "发货仓名称", "基准时效小时"], 1):
    put(ws, 11, j, h, bold=True, fill=HDR)
for i, r in enumerate(ROUTES):
    put(ws, 12 + i, 1, r[0]); put(ws, 12 + i, 2, r[1])
    put(ws, 12 + i, 3, r[2]); put(ws, 12 + i, 4, WH_BY_CODE[r[2]][1])
    put(ws, 12 + i, 5, r[3], fmt=INT)
for j, h in enumerate(["品类代码", "品类名称"], 1):
    put(ws, 18, j, h, bold=True, fill=HDR)
for i, c in enumerate(CATEGORIES):
    put(ws, 19 + i, 1, c[0]); put(ws, 19 + i, 2, c[1])
for j, h in enumerate(["仓库代码", "仓库名称"], 1):
    put(ws, 23, j, h, bold=True, fill=HDR)
for i, w in enumerate(WAREHOUSES):
    put(ws, 24 + i, 1, w[0]); put(ws, 24 + i, 2, w[1])
for j, h in enumerate(["SLA档位代码", "SLA档位名称", "时效偏移小时"], 1):
    put(ws, 29, j, h, bold=True, fill=HDR)
for i, s in enumerate(SLAS):
    put(ws, 30 + i, 1, s[0]); put(ws, 30 + i, 2, s[1]); put(ws, 30 + i, 3, s[2], fmt=INT)
put(ws, 34, 1, "口径：承运商/线路/品类/仓库/SLA主数据与附件02一致；本表为公式唯一查找源。", bold=False).font = NF
ws.merge_cells("A34:E34")
autowidth(ws, [16, 22, 14, 14, 14])
wrap_all(ws, 1)
ws.freeze_panes = "A3"

# == 核算口径 ==
ws = wb.create_sheet("核算口径")
ws.cell(1, 1, f"{ENTITY} · 准时率核算口径与判定规则").font = TF
ws.merge_cells("A1:E1")
params = [
    ("核算月份", PERIOD, None), ("数据截止日", CUTOFF.isoformat(), None),
    ("准时率A线", 0.9700, PCT6), ("SLA达标率A线", 0.9500, PCT6),
    ("准时率B线", 0.9500, PCT6), ("SLA达标率B线", 0.9300, PCT6),
    ("准时率C线", 0.9300, PCT6), ("SLA达标率C线", 0.9000, PCT6),
    ("遗失红线（LS01单数）", LOSS_RED, INT), ("破损红线（CT05+LR02单数）", DMG_RED, INT),
]
for i, (label, val, fmt) in enumerate(params):
    put(ws, 3 + i, 1, label, bold=True)
    put(ws, 3 + i, 2, val, fmt=fmt)
put(ws, 14, 1, "判定规则", bold=True)
rules = [
    "有效口径：归因类别=不可控（WX01暴雨洪涝/TR01交通管制）的运单剔除出分母，须保留举证链（官方证明+承运商报备）。",
    "准时判定：已签收且实际签收时间≤承诺送达时间；未签收运单准时判0并单列「未签收」时段。",
    "SLA达标判定：准时=1且归因类别不属于{承运商责任,逆向专线}；发货方/客户责任不影响承运商SLA判定。",
    "逾期时长=实际签收-承诺送达（小时，负值为提前）；时段分档界12/24/48小时，界值归下档。",
    "异常归因：异常代码→归因类别映射唯一事实源为下方「异常代码字典」，六类归因互斥。",
    "考核分档：准时率×SLA达标率双指标分档（A/B/C/D），遗失≥2或破损≥4时A/B档封顶为C档。",
]
for i, t in enumerate(rules):
    put(ws, 15 + i, 1, t).font = NF
    ws.merge_cells(start_row=15 + i, start_column=1, end_row=15 + i, end_column=5)
    ws.row_dimensions[15 + i].height = 28
for j, h in enumerate(["异常代码", "异常描述", "归因类别", "剔除/适用说明", "举证要点"], 1):
    put(ws, 23, j, h, bold=True, fill=HDR)
for i, e in enumerate(EXC_CODES):
    for j, v in enumerate(e, 1):
        put(ws, 24 + i, j, v)
put(ws, 41, 1, "考核档位→结论映射", bold=True)
for j, h in enumerate(["考核档位", "考核结论"], 1):
    put(ws, 42, j, h, bold=True, fill=HDR)
GRADE_CONCL = {"A-优秀": "标杆激励", "B-良好": "正常考核", "C-合格": "限期改进", "D-不合格": "专项整改"}
for i, g in enumerate(["A-优秀", "B-良好", "C-合格", "D-不合格"]):
    put(ws, 43 + i, 1, g); put(ws, 43 + i, 2, GRADE_CONCL[g])
put(ws, 48, 1, "归因类别定义", bold=True)
for j, h in enumerate(["归因类别", "定义", "是否计入有效口径"], 1):
    put(ws, 49, j, h, bold=True, fill=HDR)
ATTR_DEF = [
    ("无异常", "全程无异常事件", "计入"),
    ("承运商责任", "分拣/干线/派送/包装/遗失等承运商环节异常", "计入"),
    ("发货方责任", "发货仓晚间交接/单证预约异常", "计入"),
    ("客户责任", "地址不清/拒收改约/联系不上", "计入"),
    ("逆向专线", "退货逆向干线延误/逆向破损", "计入"),
    ("不可控", "天气WX01/交通管制TR01且举证链完整", "剔除"),
]
for i, a in enumerate(ATTR_DEF):
    for j, v in enumerate(a, 1):
        put(ws, 50 + i, j, v)
put(ws, 57, 1, "时段分档定义", bold=True)
for j, h in enumerate(["时段分档", "界定"], 1):
    put(ws, 58, j, h, bold=True, fill=HDR)
for i, (b, d) in enumerate(zip(BUCKET_NAMES, ["签收时差≤0", "0<签收时差≤12h", "12<签收时差≤24h",
                                             "24<签收时差≤48h", "签收时差>48h", "截至截止日未签收"])):
    put(ws, 59 + i, 1, b); put(ws, 59 + i, 2, d)
autowidth(ws, [22, 14, 14, 18, 56])
wrap_all(ws, 1)
ws.freeze_panes = "A3"

# == 运单核算底稿（645行；维度名/归因/有效/SLA为公式列，准时/时差/时段为核定标记） ==
BG_SHEET = "运单核算底稿"
CAR_D = "'主数据字典'!$A$4:$C$9"
RT_D = "'主数据字典'!$A$12:$E$16"
CAT_D = "'主数据字典'!$A$19:$B$21"
WH_D = "'主数据字典'!$A$24:$B$27"
SLA_D = "'主数据字典'!$A$30:$C$32"
EXC_D = "'核算口径'!$A$24:$E$39"
GRADE_MAP = "'核算口径'!$A$43:$B$46"
BG_LAST = 3 + N   # 648
BG_C = lambda col: f"'{BG_SHEET}'!${col}$4:${col}${BG_LAST}"

ws = wb.create_sheet(BG_SHEET)
ws.cell(1, 1, f"{ENTITY} · 运单核算底稿（{N}条运单；口径见「核算口径」）").font = TF
ws.merge_cells("A1:Z1")
bg_headers = ["序号", "运单号", "承运商代码", "承运商名称", "线路代码", "线路名称",
              "发货仓代码", "发货仓名称", "品类代码", "品类名称", "SLA档位代码", "SLA档位名称",
              "揽收时间", "承诺送达时间", "实际签收时间", "签收标记", "退货逆向标记", "天气管制标记",
              "交通管制标记", "异常代码", "归因类别", "有效口径标记", "准时标记", "SLA达标标记",
              "签收时差(h)", "时段分档"]
for j, h in enumerate(bg_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
ship_sorted = sorted(SHIPMENTS, key=lambda s: s["seq"])
for i, s in enumerate(ship_sorted):
    r = 4 + i
    car = CAR_BY_CODE[s["carrier"]]
    rt = RT_BY_CODE[s["route"]]
    cat = CAT_BY_CODE[s["cat"]]
    wh = WH_BY_CODE[s["wh"]]
    sla = SLA_BY_CODE[s["sla"]]
    row = [
        s["seq"], s["id"], s["carrier"],
        (f"=VLOOKUP(C{r},{CAR_D},2,FALSE)", car[1]),
        s["route"],
        (f"=VLOOKUP(E{r},{RT_D},2,FALSE)", rt[1]),
        s["wh"],
        (f"=VLOOKUP(G{r},{WH_D},2,FALSE)", wh[1]),
        s["cat"],
        (f"=VLOOKUP(I{r},{CAT_D},2,FALSE)", cat[1]),
        s["sla"],
        (f"=VLOOKUP(K{r},{SLA_D},2,FALSE)", sla[1]),
        s["pickup"], s["promised"], s["actual"], s["sign"], s["ret"], s["wx"], s["tr"],
        s["exc"],
        (f"=VLOOKUP(T{r},{EXC_D},3,FALSE)", s["attr"]),
        (f'=IF(U{r}="不可控",0,1)', s["eff"]),
        s["ot"],
        (f'=IF(W{r}=1,IF(OR(U{r}="承运商责任",U{r}="逆向专线"),0,1),0)', s["sla_ok"]),
        (round(s["delay_h"], 1) if s["delay_h"] is not None else None),
        s["bucket"],
    ]
    fmts = {13: "yyyy-mm-dd hh:mm", 14: "yyyy-mm-dd hh:mm", 15: "yyyy-mm-dd hh:mm",
            16: INT, 17: INT, 18: INT, 19: INT, 23: INT, 24: INT, 25: HR1}
    for j, v in enumerate(row, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
ws.cell(BG_LAST + 2, 1, "口径备注：V列=有效口径标记（1计入/0剔除不可控）；W列=准时标记（已签收且实际≤承诺）；"
        "X列=SLA达标标记（准时且非承运商/逆向责任）；Z列时段分档界12/24/48h；未签收单列「未签收」。").font = NF
ws.merge_cells(start_row=BG_LAST + 2, start_column=1, end_row=BG_LAST + 2, end_column=10)
autowidth(ws, [7, 15, 10, 11, 9, 15, 10, 10, 10, 11, 10, 10, 17, 17, 17, 8, 10, 9, 9, 9, 10, 9, 8, 9, 11, 9])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# == 承运商绩效考核表 ==
KS_SHEET = "承运商绩效考核表"
ws = wb.create_sheet(KS_SHEET)
ws.cell(1, 1, f"{ENTITY} · 承运商绩效考核表（2026-10）").font = TF
ws.merge_cells("A1:P1")
ks_headers = ["承运商代码", "承运商名称", "承运商类型", "总运单数", "有效运单数", "准时单数", "准时率",
              "SLA达标单数", "SLA达标率", "未签收数", "遗失数(LS01)", "破损数(CT05+LR02)",
              "基础档位", "最终档位", "考核结论", "整改建议"]
for j, h in enumerate(ks_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
THR = "'核算口径'"
GRADE_BASE_F = (f'=IF(AND(G{{r}}>={THR}!$B$5,I{{r}}>={THR}!$B$6),"A-优秀",'
                f'IF(AND(G{{r}}>={THR}!$B$7,I{{r}}>={THR}!$B$8),"B-良好",'
                f'IF(AND(G{{r}}>={THR}!$B$9,I{{r}}>={THR}!$B$10),"C-合格","D-不合格")))')
GRADE_FINAL_F = (f'=IF(OR(K{{r}}>={THR}!$B$11,L{{r}}>={THR}!$B$12),'
                 f'IF(OR(M{{r}}="A-优秀",M{{r}}="B-良好"),"C-合格",M{{r}}),M{{r}})')
def top_fault_text(car):
    cnt = Counter(s["exc"] for s in SHIPMENTS
                  if s["carrier"] == car and s["eff"] == 1 and s["exc"] != "E00")
    if not cnt:
        return "无"
    code, n = cnt.most_common(1)[0]
    return f"{code}{EXC_BY_CODE[code][1]}×{n}"
for i, c in enumerate(CAR_CODES):
    r = 4 + i
    m = CAR_METRICS[c]
    car = CAR_BY_CODE[c]
    sugg = SUGGESTIONS[c]
    row = [
        c,
        (f"=VLOOKUP(A{r},{CAR_D},2,FALSE)", car[1]),
        (f"=VLOOKUP(A{r},{CAR_D},3,FALSE)", car[2]),
        (f"=COUNTIF({BG_C('C')},A{r})", m["total"]),
        (f"=COUNTIFS({BG_C('C')},A{r},{BG_C('V')},1)", m["effective"]),
        (f"=SUMIFS({BG_C('W')},{BG_C('C')},A{r},{BG_C('V')},1)", m["ontime"]),
        (f"=IF(E{r}=0,0,F{r}/MAX(E{r},1))", m["ot_rate"]),
        (f"=SUMIFS({BG_C('X')},{BG_C('C')},A{r},{BG_C('V')},1)", m["sla_ok"]),
        (f"=IF(E{r}=0,0,H{r}/MAX(E{r},1))", m["sla_rate"]),
        (f"=COUNTIFS({BG_C('C')},A{r},{BG_C('V')},1,{BG_C('P')},0)",
         sum(1 for s in SHIPMENTS if s["carrier"] == c and s["sign"] == 0)),
        (f"=COUNTIFS({BG_C('C')},A{r},{BG_C('T')},\"LS01\")", m["loss"]),
        (f"=COUNTIFS({BG_C('C')},A{r},{BG_C('T')},\"CT05\")+COUNTIFS({BG_C('C')},A{r},{BG_C('T')},\"LR02\")", m["dmg"]),
        (GRADE_BASE_F.format(r=r), m["grade_base"]),
        (GRADE_FINAL_F.format(r=r), m["grade"]),
        (f"=VLOOKUP(N{r},{GRADE_MAP},2,FALSE)", GRADE_CONCL[m["grade"]]),
        sugg,
    ]
    fmts = {4: INT, 5: INT, 6: INT, 7: PCT6, 8: INT, 9: PCT6, 10: INT, 11: INT, 12: INT}
    for j, v in enumerate(row, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
# 合计行
r = 10
put(ws, r, 1, "合计", bold=True)
tot = {k: sum(CAR_METRICS[c][k] for c in CAR_CODES) for k in ("total", "effective", "ontime", "sla_ok")}
tot_loss = TOTAL_LOSS
tot_dmg = TOTAL_DMG
tot_unsigned = unsigned_cnt
row10 = [
    "", "", "",
    (f"=SUM(D4:D9)", tot["total"]), (f"=SUM(E4:E9)", tot["effective"]),
    (f"=SUM(F4:F9)", tot["ontime"]), (f"=IF(E10=0,0,F10/MAX(E10,1))", OVERALL["ot_rate"]),
    (f"=SUM(H4:H9)", tot["sla_ok"]), (f"=IF(E10=0,0,H10/MAX(E10,1))", OVERALL["sla_rate"]),
    (f"=SUM(J4:J9)", tot_unsigned), (f"=SUM(K4:K9)", tot_loss), (f"=SUM(L4:L9)", tot_dmg),
    "", "", "", "全网合计=各承运商合计",
]
for j, v in enumerate(row10, 1):
    put(ws, r, j, v, fmt={4: INT, 5: INT, 6: INT, 7: PCT6, 8: INT, 9: PCT6, 10: INT, 11: INT, 12: INT}.get(j), bold=True)
put(ws, 12, 1, "口径：准时率=准时单数/有效运单数；SLA达标率=SLA达标单数/有效运单数；"
    "有效口径剔除不可控异常（WX01/TR01且举证链完整）；未签收单计入有效口径但准时/SLA判0；"
    "遗失≥2或破损≥4时A/B档封顶C档。", bold=False).font = NF
ws.merge_cells("A12:P12")
autowidth(ws, [10, 12, 12, 10, 11, 10, 10, 12, 10, 10, 12, 14, 10, 10, 10, 72])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# == 核算明细（承运商×线路×品类 = 90行） ==
MX_SHEET = "核算明细"
ws = wb.create_sheet(MX_SHEET)
ws.cell(1, 1, f"{ENTITY} · 承运商×线路×品类核算明细（90组合）").font = TF
ws.merge_cells("A1:M1")
mx_headers = ["承运商代码", "承运商名称", "线路代码", "线路名称", "品类代码", "品类名称", "发货仓名称",
              "总单数", "有效单数", "准时单数", "SLA达标单数", "准时率", "SLA达标率"]
for j, h in enumerate(mx_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
for i, (car, rt, cat) in enumerate(CELLS):
    r = 4 + i
    cell = CELL_METRICS[(car, rt, cat)]
    row = [
        car,
        (f"=VLOOKUP(A{r},{CAR_D},2,FALSE)", CAR_BY_CODE[car][1]),
        rt,
        (f"=VLOOKUP(C{r},{RT_D},2,FALSE)", RT_BY_CODE[rt][1]),
        cat,
        (f"=VLOOKUP(E{r},{CAT_D},2,FALSE)", CAT_BY_CODE[cat][1]),
        (f"=VLOOKUP(C{r},{RT_D},4,FALSE)", WH_BY_CODE[RT_BY_CODE[rt][2]][1]),
        (f"=COUNTIFS({BG_C('C')},A{r},{BG_C('E')},C{r},{BG_C('I')},E{r})", cell["total"]),
        (f"=COUNTIFS({BG_C('C')},A{r},{BG_C('E')},C{r},{BG_C('I')},E{r},{BG_C('V')},1)", cell["effective"]),
        (f"=SUMIFS({BG_C('W')},{BG_C('C')},A{r},{BG_C('E')},C{r},{BG_C('I')},E{r},{BG_C('V')},1)", cell["ontime"]),
        (f"=SUMIFS({BG_C('X')},{BG_C('C')},A{r},{BG_C('E')},C{r},{BG_C('I')},E{r},{BG_C('V')},1)", cell["sla_ok"]),
        (f"=IF(I{r}=0,0,J{r}/MAX(I{r},1))", cell["ot_rate"]),
        (f"=IF(I{r}=0,0,K{r}/MAX(I{r},1))", cell["sla_rate"]),
    ]
    fmts = {8: INT, 9: INT, 10: INT, 11: INT, 12: PCT6, 13: PCT6}
    for j, v in enumerate(row, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
put(ws, 95, 1, "口径：每行=承运商×线路×品类组合；发货仓由线路唯一确定；"
    "有效口径剔除不可控异常；行合计与承运商绩效考核表一致。", bold=False).font = NF
ws.merge_cells("A95:M95")
autowidth(ws, [10, 11, 9, 15, 10, 11, 10, 9, 10, 10, 12, 10, 10])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# == 逾期时长分布（承运商×时段分档矩阵） ==
DS_SHEET = "逾期时长分布"
CAR_BUCKET = {c: Counter(s["bucket"] for s in SHIPMENTS if s["carrier"] == c and s["eff"] == 1)
              for c in CAR_CODES}
ws = wb.create_sheet(DS_SHEET)
ws.cell(1, 1, f"{ENTITY} · 逾期时长分布（有效口径，承运商×时段分档）").font = TF
ws.merge_cells("A1:I1")
for j, h in enumerate(["承运商代码", "承运商名称"] + BUCKET_NAMES + ["合计"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
for i, c in enumerate(CAR_CODES):
    r = 4 + i
    put(ws, r, 1, c)
    put(ws, r, 2, (f"=VLOOKUP(A{r},{CAR_D},2,FALSE)", CAR_BY_CODE[c][1]))
    for j, b in enumerate(BUCKET_NAMES):
        put(ws, r, 3 + j, (f"=COUNTIFS({BG_C('C')},A{r},{BG_C('V')},1,{BG_C('Z')},\"{b}\")",
                            CAR_BUCKET[c][b]), fmt=INT)
    put(ws, r, 9, (f"=SUM(C{r}:H{r})", CAR_METRICS[c]["effective"]), fmt=INT, bold=True)
put(ws, 10, 1, "合计", bold=True)
for j, b in enumerate(BUCKET_NAMES):
    col = get_column_letter(3 + j)
    put(ws, 10, 3 + j, (f"=SUM({col}4:{col}9)", BUCKET_EFF[b]), fmt=INT, bold=True)
put(ws, 10, 9, ("=SUM(I4:I9)", OVERALL["effective"]), fmt=INT, bold=True)
put(ws, 11, 1, "占比", bold=True)
for j in range(6):
    col = get_column_letter(3 + j)
    put(ws, 11, 3 + j, (f"={col}10/$I$10", BUCKET_EFF[BUCKET_NAMES[j]] / OVERALL["effective"]), fmt=PCT6)
put(ws, 11, 9, ("=I10/$I$10", 1.0), fmt=PCT6)
put(ws, 13, 1, "口径：仅统计有效运单（剔除不可控）；未签收单单列；"
    "时段界12/24/48小时，界值归下档。", bold=False).font = NF
ws.merge_cells("A13:I13")
autowidth(ws, [10, 12, 8, 9, 9, 9, 9, 9, 10])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# == 异常归因分析（归因类别×承运商矩阵，全部运单口径） ==
AT_SHEET = "异常归因分析"
ATTR_EVIDENCE = {
    "无异常": "—",
    "承运商责任": "分拣/干线/派送/包装/遗失对应举证，见核算口径异常字典",
    "发货方责任": "出库时间戳+交接签收单/预约记录+单证流转记录",
    "客户责任": "客服沟通录音+地址核实记录/客服工单+改约凭证",
    "逆向专线": "逆向运单轨迹+退货预约记录/逆向破损照片+退货签收记录",
    "不可控": "气象部门预警+交通管制通告+承运商异常报备记录（双要件）",
}
CAR_ATTR = {c: Counter(s["attr"] for s in SHIPMENTS if s["carrier"] == c) for c in CAR_CODES}
ws = wb.create_sheet(AT_SHEET)
ws.cell(1, 1, f"{ENTITY} · 异常归因分析（全部运单口径；不可控=已剔除对象）").font = TF
ws.merge_cells("A1:J1")
for j, h in enumerate(["归因类别＼承运商"] + CAR_CODES + ["合计", "涉及异常代码", "举证要点"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
ATTR_CODES_TXT = {a: "、".join(e[0] for e in EXC_CODES if e[2] == a) or "—" for a in ATTR_CATS}
for i, a in enumerate(ATTR_CATS):
    r = 4 + i
    put(ws, r, 1, a, bold=(a == "不可控"))
    for j, c in enumerate(CAR_CODES):
        put(ws, r, 2 + j, (f"=COUNTIFS({BG_C('C')},\"{c}\",{BG_C('U')},\"{a}\")",
                            CAR_ATTR[c][a]), fmt=INT)
    put(ws, r, 8, (f"=SUM(B{r}:G{r})", sum(CAR_ATTR[c][a] for c in CAR_CODES)), fmt=INT, bold=True)
    put(ws, r, 9, ATTR_CODES_TXT[a])
    put(ws, r, 10, ATTR_EVIDENCE[a])
put(ws, 10, 1, "合计", bold=True)
for j, c in enumerate(CAR_CODES):
    col = get_column_letter(2 + j)
    put(ws, 10, 2 + j, (f"=SUM({col}4:{col}9)", sum(CAR_ATTR[c].values())), fmt=INT, bold=True)
put(ws, 10, 8, ("=SUM(H4:H9)", N), fmt=INT, bold=True)
put(ws, 12, 1, "口径：归因按全部运单统计（含已剔除的不可控单）；"
    "不可控列=有效口径剔除数；举证要点详见「核算口径」异常代码字典。", bold=False).font = NF
ws.merge_cells("A12:J12")
autowidth(ws, [12, 8, 8, 8, 8, 8, 8, 8, 22, 52])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# == 整改建议清单 ==
ws = wb.create_sheet("整改建议清单")
ws.cell(1, 1, f"{ENTITY} · 承运商绩效整改建议清单（2026-10考核）").font = TF
ws.merge_cells("A1:H1")
for j, h in enumerate(["承运商代码", "承运商名称", "考核档位", "考核结论", "关键短板", "整改建议", "责任岗位", "完成时限"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
for i, c in enumerate(CAR_CODES):
    r = 4 + i
    m = CAR_METRICS[c]
    fault_cnt = Counter(s["exc"] for s in SHIPMENTS
                        if s["carrier"] == c and s["eff"] == 1 and s["exc"] != "E00"
                        and CODE2ATTR[s["exc"]] in ("承运商责任", "逆向专线"))
    fault_txt = "、".join(f"{EXC_BY_CODE[k][1]}×{n}" for k, n in fault_cnt.most_common(2)) or "无"
    short = (f"档位{m['grade']}；准时率{m['ot_rate']*100:.2f}%/SLA达标率{m['sla_rate']*100:.2f}%；"
             f"遗失{m['loss']}单/破损{m['dmg']}单；主要异常{fault_txt}")
    row = [
        c,
        (f"=VLOOKUP(A{r},{CAR_D},2,FALSE)", CAR_BY_CODE[c][1]),
        (f"='{KS_SHEET}'!N{r}", m["grade"]),
        (f"='{KS_SHEET}'!O{r}", GRADE_CONCL[m["grade"]]),
        short, SUGGESTIONS[c], SUG_OWNERS[c], SUG_DEADLINES[c],
    ]
    for j, v in enumerate(row, 1):
        put(ws, r, j, v)
autowidth(ws, [10, 12, 10, 10, 56, 72, 18, 14])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# == 统计与核验 ==
ws = wb.create_sheet("统计与核验")
ws.cell(1, 1, f"{ENTITY} · 统计闭合与核验说明").font = TF
ws.merge_cells("A1:F1")
for j, h in enumerate(["核验项", "公式结果", "期望值", "差异", "结果", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
BG_LAST_R = BG_LAST
KS_R = lambda r: f"'{KS_SHEET}'!{r}"
checks = [
    ("运单总数", f"=COUNTA({BG_C('B')})", N, f"=SUM({KS_R('D4:D9')})", N, "底稿=考核表合计"),
    ("有效运单数", f"=COUNTIF({BG_C('V')},1)", OVERALL["effective"], f"=SUM({KS_R('E4:E9')})", OVERALL["effective"], "剔除不可控后"),
    ("剔除运单数", f"=COUNTIF({BG_C('V')},0)", OVERALL["excluded"], f"=COUNTIF({BG_C('U')},\"不可控\")", OVERALL["excluded"], "有效标记=归因不可控"),
    ("准时单数", f"=SUMIFS({BG_C('W')},{BG_C('V')},1)", OVERALL["ontime"], f"=SUM({KS_R('F4:F9')})", OVERALL["ontime"], "有效口径"),
    ("SLA达标单数", f"=SUMIFS({BG_C('X')},{BG_C('V')},1)", OVERALL["sla_ok"], f"=SUM({KS_R('H4:H9')})", OVERALL["sla_ok"], "有效口径"),
    ("未签收数", f"=COUNTIFS({BG_C('P')},0,{BG_C('V')},1)", unsigned_cnt, f"=SUM({KS_R('J4:J9')})", unsigned_cnt, "计入有效口径"),
    ("遗失异常数", f"=COUNTIF({BG_C('T')},\"LS01\")", TOTAL_LOSS, f"=SUM({KS_R('K4:K9')})", TOTAL_LOSS, "LS01全网"),
    ("破损异常数", f"=COUNTIF({BG_C('T')},\"CT05\")+COUNTIF({BG_C('T')},\"LR02\")", TOTAL_DMG, f"=SUM({KS_R('L4:L9')})", TOTAL_DMG, "CT05+LR02全网"),
    ("时段分档合计", f"=SUM('{DS_SHEET}'!I4:I9)", OVERALL["effective"], f"=COUNTIF({BG_C('V')},1)", OVERALL["effective"], "分布行合计=有效数"),
    ("归因合计", f"=SUM('{AT_SHEET}'!H4:H9)", N, f"=COUNTA({BG_C('B')})", N, "归因列合计=总单数"),
    ("档位分布合计", (f"=COUNTIF({KS_R('N4:N9')},\"A-优秀\")+COUNTIF({KS_R('N4:N9')},\"B-良好\")"
                     f"+COUNTIF({KS_R('N4:N9')},\"C-合格\")+COUNTIF({KS_R('N4:N9')},\"D-不合格\")"), 6,
     f"=COUNTA({KS_R('A4:A9')})", 6, "四档互斥合计=6家"),
    ("核算明细合计", f"=SUM('{MX_SHEET}'!H4:H93)", N, f"=COUNTA({BG_C('B')})", N, "90组合行合计=总单数"),
    ("核算明细有效合计", f"=SUM('{MX_SHEET}'!I4:I93)", OVERALL["effective"], f"=COUNTIF({BG_C('V')},1)", OVERALL["effective"], "组合有效合计=有效数"),
    ("全网准时率", f"=SUM({KS_R('F4:F9')})/SUM({KS_R('E4:E9')})", OVERALL["ot_rate"],
     f"=SUMIFS({BG_C('W')},{BG_C('V')},1)/COUNTIF({BG_C('V')},1)", OVERALL["ot_rate"], "两条路径一致"),
    ("全网SLA达标率", f"=SUM({KS_R('H4:H9')})/SUM({KS_R('E4:E9')})", OVERALL["sla_rate"],
     f"=SUMIFS({BG_C('X')},{BG_C('V')},1)/COUNTIF({BG_C('V')},1)", OVERALL["sla_rate"], "两条路径一致"),
]
for i, (name, lf, lv, rf, rv, note) in enumerate(checks, 4):
    put(ws, i, 1, name)
    put(ws, i, 2, (lf, lv), fmt=PCT6 if "率" in name else INT)
    put(ws, i, 3, (rf, rv), fmt=PCT6 if "率" in name else INT)
    put(ws, i, 4, (f"=ROUND(B{i}-C{i},9)", 0.0), fmt=INTG)
    put(ws, i, 5, (f'=IF(ABS(D{i})<0.000001,"通过","失败")', "通过"))
    put(ws, i, 6, note)
notes = [
    "勾稽要求：运单总数=有效+剔除；承运商合计=全网合计；90组合行合计=承运商合计；分项合计=合计，差异必须为0。",
    "不可控异常（WX01/TR01）凭举证链剔除出有效口径，原始记录保留于运单核算底稿；剔除数=归因「不可控」计数。",
    "未签收运单计入有效口径（承运商责任），准时/SLA判0，单列「未签收」时段分档。",
    "比率保留6位小数（百分比）；全部比率公式分母用MAX(分母,1)守卫除零。",
]
for k, n in enumerate(notes, 4 + len(checks) + 1):
    put(ws, k, 1, n).font = NF
    ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=6)
autowidth(ws, [18, 16, 16, 12, 8, 44])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

err = validate_formula_semantics(wb)
print("formula_semantics_max_error=", err)
out = os.path.join(DEL, "承运商准时率月度核算报告.xlsx")
save_cached(wb, out)
print("saved", out)

# ---------- stats.json ----------
stats = {
    "tid": TID, "entity": ENTITY, "company": COMPANY, "period": PERIOD,
    "cutoff": CUTOFF.isoformat(),
    "shipments": N, "cells": len(CELLS), "carriers": len(CAR_CODES),
    "routes": len(RT_CODES), "categories": len(CAT_CODES), "warehouses": len(WH_CODES),
    "unsigned": unsigned_cnt, "excluded": OVERALL["excluded"],
    "effective": OVERALL["effective"],
    "overall_ot_rate": OVERALL["ot_rate"], "overall_sla_rate": OVERALL["sla_rate"],
    "ontime": OVERALL["ontime"], "sla_ok": OVERALL["sla_ok"],
    "grade_dist": {k: CNT_GRADE[k] for k in ["A-优秀", "B-良好", "C-合格", "D-不合格"]},
    "bucket_dist": {k: BUCKET_EFF[k] for k in BUCKET_NAMES},
    "attr_dist": {k: sum(CAR_ATTR[c][k] for c in CAR_CODES) for k in ATTR_CATS},
    "loss_total": TOTAL_LOSS, "dmg_total": TOTAL_DMG,
    "thresholds": {"grade_lines": GRADE_LINES, "loss_red": LOSS_RED, "dmg_red": DMG_RED,
                   "bucket_edges": BUCKET_EDGES},
    "carriers": [{
        "code": c, "name": CAR_BY_CODE[c][1], "type": CAR_BY_CODE[c][2],
        "total": CAR_METRICS[c]["total"], "effective": CAR_METRICS[c]["effective"],
        "ontime": CAR_METRICS[c]["ontime"], "sla_ok": CAR_METRICS[c]["sla_ok"],
        "ot_rate": CAR_METRICS[c]["ot_rate"], "sla_rate": CAR_METRICS[c]["sla_rate"],
        "unsigned": sum(1 for s in SHIPMENTS if s["carrier"] == c and s["sign"] == 0),
        "loss": CAR_METRICS[c]["loss"], "dmg": CAR_METRICS[c]["dmg"],
        "grade_base": CAR_METRICS[c]["grade_base"], "grade": CAR_METRICS[c]["grade"],
        "conclusion": CAR_METRICS[c]["conclusion"], "suggestion": SUGGESTIONS[c],
        "owner": SUG_OWNERS[c], "deadline": SUG_DEADLINES[c],
        "bucket": {k: CAR_BUCKET[c][k] for k in BUCKET_NAMES},
    } for c in CAR_CODES],
    "attachments": ["附件01_核算任务书与口径规则.xlsx", "附件02_承运商线路品类主数据.xlsx",
                    "附件03_运单明细台账.xlsx", "附件04_异常代码与举证规则.xlsx",
                    "附件05_SLA协议与考核规则.xlsx"],
    "deliverable": "承运商准时率月度核算报告.xlsx",
    "formula_semantics_max_error": err,
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=1)
print("stats.json written")
