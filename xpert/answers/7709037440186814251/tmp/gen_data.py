#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037440186814251 监控新客激活漏斗（P2 meta_hit=false）
# 场景：棉朵BloomBaby 2026双11新客激活实时监控：7级漏斗+8渠道质量分级(S/A/B/C/D)+异常预警(AL-01~12)。
# 窗口2026-10-20~11-15共27天；峰值日10-31/11-01/11-02/11-03/11-11按小时级监控。
# 全部数字由本脚本机械重算：日级漏斗->小时拆分->窗口指标->质量分->告警判定->stats.json。
import json
import os
import sys
import zlib
from collections import OrderedDict
from datetime import date, timedelta

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all, TITLE_FONT  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

BRAND = '棉朵BloomBaby'
CAMPAIGN = '2026双11新客激活战役'
WINDOW_START = date(2026, 10, 20)
WINDOW_END = date(2026, 11, 15)
DAYS = [(WINDOW_START + timedelta(days=i)).isoformat() for i in range(27)]
assert DAYS[0] == '2026-10-20' and DAYS[-1] == '2026-11-15' and len(DAYS) == 27

PEAK_DAYS = ['2026-10-31', '2026-11-01', '2026-11-02', '2026-11-03', '2026-11-11']
RAMP_DAYS = ['2026-10-30']
TAIL_DAYS = ['2026-11-04', '2026-11-05', '2026-11-06', '2026-11-07', '2026-11-08',
             '2026-11-09', '2026-11-10', '2026-11-12', '2026-11-13', '2026-11-14', '2026-11-15']
NORMAL_DAYS = [d for d in DAYS if d not in PEAK_DAYS + RAMP_DAYS + TAIL_DAYS]
assert len(NORMAL_DAYS) == 10 and len(PEAK_DAYS) + len(RAMP_DAYS) + len(TAIL_DAYS) + len(NORMAL_DAYS) == 27

# 日权重=当日计划系数（常规1.0/预热1.35/峰值见表/峰后1.10）
PEAK_W = {'2026-10-31': 2.2, '2026-11-01': 2.6, '2026-11-02': 2.4, '2026-11-03': 2.0, '2026-11-11': 2.8}
DAY_W = {d: (PEAK_W[d] if d in PEAK_W else 1.35 if d in RAMP_DAYS else 1.10 if d in TAIL_DAYS else 1.0)
         for d in DAYS}
WSUM = sum(DAY_W.values())

# ============ 渠道参数 ============
# reg=常规日注册基数; vpr=每注册访问数; vr=曝光->访问率; task/cart/order/pay=条件转化率
# aov=新客首单AOV; refund=72h退款率(常规); repur=7日复购率; cpa=每激活获客成本;
# comm=达人佣金率(GMV口径); attr=付费归因点击覆盖率; peak_cpa/peak_refund=峰值日系数
CH = OrderedDict([
    ('CH01', dict(name='天猫关键词广告（万相台无界·搜索）', kind='paid', reg=640, vpr=9.0, vr=0.045,
                  task=0.68, cart=0.47, order=0.60, pay=0.90, aov=318.0, refund=0.032, repur=0.072,
                  cpa=118.0, attr=0.93, peak_cpa=1.12, peak_refund=1.10)),
    ('CH02', dict(name='抖音千川信息流', kind='paid', reg=520, vpr=8.0, vr=0.052,
                  task=0.58, cart=0.42, order=0.52, pay=0.90, aov=236.0, refund=0.068, repur=0.041,
                  cpa=190.0, attr=0.88, peak_cpa=1.15, peak_refund=1.15)),
    ('CH03', dict(name='小红书聚光', kind='paid', reg=255, vpr=7.0, vr=0.058,
                  task=0.70, cart=0.52, order=0.62, pay=0.93, aov=356.0, refund=0.041, repur=0.072,
                  cpa=108.0, attr=0.91, peak_cpa=1.15, peak_refund=1.12)),
    ('CH04', dict(name='微信生态投放（视频号+公众号）', kind='paid', reg=205, vpr=8.0, vr=0.050,
                  task=0.72, cart=0.55, order=0.60, pay=0.94, aov=342.0, refund=0.035, repur=0.098,
                  cpa=88.0, attr=0.90, peak_cpa=1.10, peak_refund=1.10)),
    ('CH05', dict(name='抖音/快手达人直播带货', kind='commission', reg=300, vpr=6.0, vr=0.075,
                  task=0.54, cart=0.42, order=0.52, pay=0.88, aov=258.0, refund=0.078, repur=0.066,
                  cpa=None, comm=0.21, attr=0.79, peak_cpa=1.0, peak_refund=1.35)),
    ('CH06', dict(name='京东搜索广告', kind='paid', reg=235, vpr=10.0, vr=0.042,
                  task=0.63, cart=0.46, order=0.56, pay=0.91, aov=305.0, refund=0.038, repur=0.061,
                  cpa=142.0, attr=0.89, peak_cpa=1.12, peak_refund=1.10)),
    ('CH07', dict(name='自然流量/品牌词（无付费归因）', kind='organic', reg=330, vpr=4.0, vr=0.090,
                  task=0.75, cart=0.58, order=0.65, pay=0.95, aov=389.0, refund=0.029, repur=0.088,
                  cpa=0.0, attr=0.97, peak_cpa=1.0, peak_refund=1.05)),
    ('CH08', dict(name='门店扫码注册+私域社群', kind='offline', reg=105, vpr=3.0, vr=0.110,
                  task=0.80, cart=0.60, order=0.68, pay=0.96, aov=375.0, refund=0.024, repur=0.124,
                  cpa=16.0, attr=0.85, peak_cpa=1.05, peak_refund=1.05)),
])
assert abs(sum(p['reg'] for p in CH.values()) - 2590) < 1e-9

# ============ 人群包 ============
# mult=激活相对系数; aov_f/ref_f/rep_f=对应指标相对系数（渠道内归一化使用）
SEGS = OrderedDict([
    ('S1', dict(name='孕产高知·预期0-6月·高消费力', mult=1.15, aov_f=1.12, ref_f=0.90, rep_f=1.10)),
    ('S2', dict(name='新生儿妈妈·0-6月·高消费力', mult=1.10, aov_f=1.08, ref_f=0.95, rep_f=1.05)),
    ('S3', dict(name='新生儿妈妈·0-6月·中消费力', mult=0.85, aov_f=0.82, ref_f=1.30, rep_f=0.80)),
    ('S4', dict(name='幼儿妈妈·7-24月·中高消费力', mult=1.00, aov_f=0.95, ref_f=1.00, rep_f=1.00)),
    ('S5', dict(name='学步家庭·25-36月·基础消费力', mult=0.72, aov_f=0.78, ref_f=1.40, rep_f=0.70)),
    ('S6', dict(name='二胎/多娃家庭·高消费力', mult=1.25, aov_f=1.18, ref_f=0.80, rep_f=1.25)),
])
MIX = {
    'CH01': {'S1': .08, 'S2': .26, 'S3': .18, 'S4': .24, 'S5': .14, 'S6': .10},
    'CH02': {'S1': .08, 'S2': .12, 'S3': .30, 'S4': .20, 'S5': .22, 'S6': .08},
    'CH03': {'S1': .22, 'S2': .30, 'S3': .12, 'S4': .18, 'S5': .08, 'S6': .10},
    'CH04': {'S1': .08, 'S2': .24, 'S3': .16, 'S4': .26, 'S5': .12, 'S6': .14},
    'CH05': {'S1': .06, 'S2': .10, 'S3': .34, 'S4': .18, 'S5': .26, 'S6': .06},
    'CH06': {'S1': .06, 'S2': .22, 'S3': .16, 'S4': .28, 'S5': .18, 'S6': .10},
    'CH07': {'S1': .10, 'S2': .28, 'S3': .14, 'S4': .24, 'S5': .12, 'S6': .12},
    'CH08': {'S1': .06, 'S2': .34, 'S3': .12, 'S4': .30, 'S5': .06, 'S6': .12},
}
for c in MIX:
    assert abs(sum(MIX[c].values()) - 1.0) < 1e-9

# ============ 确定性扰动 ============
def noise(ch, ds, amp=0.03):
    """渠道×日确定性扰动 ±3%（crc32哈希），使数据非整除均匀。"""
    h = zlib.crc32(f'{ch}|{ds}'.encode()) % 1000 / 1000.0  # [0,1)
    return 1.0 + (h - 0.5) * 2 * amp

# ============ 日级漏斗 ============
# 结构：FUN[ch][ds] = dict(imp,visit,reg,task,cart,order,pay,refund,gmv,spend)
FUN = {}
for ch, p in CH.items():
    FUN[ch] = {}
    for ds in DAYS:
        nz = noise(ch, ds)
        reg = p['reg'] * DAY_W[ds] * nz
        task = reg * p['task']
        cart = task * p['cart']
        order = cart * p['order']
        pay = order * p['pay']
        visit = reg * p['vpr']
        imp = visit / p['vr']
        # 峰值日消耗系数；达人佣金随GMV；自然流量零成本
        pf = p['peak_cpa'] if ds in PEAK_DAYS else (1.08 if ds in TAIL_DAYS else 1.0)
        if p['kind'] == 'commission':
            unit = p['aov'] * p['comm']
            pf = 1.0
        elif p['kind'] == 'organic':
            unit = 0.0
        else:
            unit = p['cpa']
        spend = pay * unit * pf
        gmv = pay * p['aov']
        rf = p['refund'] * (p['peak_refund'] if ds in PEAK_DAYS else 1.0)
        refund = pay * rf
        FUN[ch][ds] = dict(imp=imp, visit=visit, reg=reg, task=task, cart=cart,
                           order=order, pay=pay, refund=refund, gmv=gmv, spend=spend)

# ============ 峰值日小时级 ============
# 小时权重（24h归一化）；11-11 更晚更尖
H_W = [0.012, 0.008, 0.006, 0.005, 0.005, 0.008, 0.018, 0.030, 0.038, 0.042, 0.045, 0.048,
       0.050, 0.048, 0.046, 0.048, 0.055, 0.070, 0.082, 0.095, 0.105, 0.100, 0.075, 0.040]
H_W = [x / sum(H_W) for x in H_W]
H_W_1111 = [0.010, 0.006, 0.005, 0.004, 0.004, 0.007, 0.016, 0.028, 0.036, 0.042, 0.048, 0.052,
            0.055, 0.052, 0.050, 0.052, 0.060, 0.075, 0.088, 0.105, 0.120, 0.115, 0.085, 0.045]
H_W_1111 = [x / sum(H_W_1111) for x in H_W_1111]

# 事件1：CH03 小红书 11-11 注册量加码 ×1.55（AL-07消耗速率预警来源）
EXTRA_REG = {('CH03', '2026-11-11'): 1.55}
# 事件2：CH02 抖音 11-01 19-23点 落地页素材切换，task率×0.92、pay率×0.72（AL-04/AL-10来源）
H_DIP = {('CH02', '2026-11-01'): {19: (0.92, 0.72), 20: (0.92, 0.72), 21: (0.92, 0.72),
                                 22: (0.92, 0.72), 23: (0.92, 0.72)}}

HOURLY = {}  # (ch,ds,h) -> dict(reg,task,cart,order,pay)
for ds in PEAK_DAYS:
    w = H_W_1111 if ds == '2026-11-11' else H_W
    for ch, p in CH.items():
        day_reg = FUN[ch][ds]['reg'] * EXTRA_REG.get((ch, ds), 1.0)
        for h in range(24):
            reg_h = day_reg * w[h]
            tr, pr = p['task'], p['pay']
            if (ch, ds) in H_DIP and h in H_DIP[(ch, ds)]:
                dt, dp = H_DIP[(ch, ds)][h]
                tr, pr = p['task'] * dt, p['pay'] * dp
            task = reg_h * tr
            cart = task * p['cart']
            order = cart * p['order']
            pay = order * pr
            HOURLY[(ch, ds, h)] = dict(reg=reg_h, task=task, cart=cart, order=order, pay=pay)

# 峰值日FUN回填为小时合计（保证日级=小时级一致）；非峰值日已是日级
for ds in PEAK_DAYS:
    for ch, p in CH.items():
        agg = {k: 0.0 for k in ('reg', 'task', 'cart', 'order', 'pay')}
        for h in range(24):
            for k in agg:
                agg[k] += HOURLY[(ch, ds, h)][k]
        visit = agg['reg'] * p['vpr']
        imp = visit / p['vr']
        # spend/gmv/refund 按回填后pay重算（保持口径一致）
        pf = p['peak_cpa'] if p['kind'] == 'paid' else 1.0
        unit = p['aov'] * p['comm'] if p['kind'] == 'commission' else (p['cpa'] if p['kind'] != 'organic' else 0.0)
        FUN[ch][ds].update(imp=imp, visit=visit, reg=agg['reg'], task=agg['task'], cart=agg['cart'],
                           order=agg['order'], pay=agg['pay'],
                           spend=agg['pay'] * unit * pf, gmv=agg['pay'] * p['aov'],
                           refund=agg['pay'] * p['refund'] * p['peak_refund'])

# ============ 取整层（附件与stats共用此层，保证自洽） ============
def ir(x):
    return int(x + 0.5)

STAGES = ['imp', 'visit', 'reg', 'task', 'cart', 'order', 'pay']
D_INT = {}   # (ch,ds) -> int dict
for ch in CH:
    for ds in DAYS:
        f = FUN[ch][ds]
        row = {k: ir(f[k]) for k in STAGES}
        row['refund'] = ir(f['refund'])
        row['gmv'] = round(f['gmv'], 2)
        row['spend'] = round(f['spend'], 2)
        D_INT[(ch, ds)] = row

# 小时级取整
H_INT = {}
for key, f in HOURLY.items():
    H_INT[key] = {k: ir(f[k]) for k in ('reg', 'task', 'cart', 'order', 'pay')}
# 峰值日D_INT由H_INT汇总回填（与小时表严格一致）
for ds in PEAK_DAYS:
    for ch in CH:
        agg = {k: sum(H_INT[(ch, ds, h)][k] for h in range(24)) for k in ('reg', 'task', 'cart', 'order', 'pay')}
        p = CH[ch]
        row = {k: agg[k] for k in ('reg', 'task', 'cart', 'order', 'pay')}
        row['imp'] = ir(agg['reg'] * p['vpr'] / p['vr'])
        row['visit'] = ir(agg['reg'] * p['vpr'])
        pf = p['peak_cpa'] if p['kind'] == 'paid' else 1.0
        unit = p['aov'] * p['comm'] if p['kind'] == 'commission' else (p['cpa'] if p['kind'] != 'organic' else 0.0)
        row['refund'] = ir(agg['pay'] * p['refund'] * p['peak_refund'])
        row['gmv'] = round(agg['pay'] * p['aov'], 2)
        row['spend'] = round(agg['pay'] * unit * pf, 2)
        D_INT[(ch, ds)] = row

# ============ 窗口指标 ============
def agg_days(ch, dates):
    out = {k: 0 for k in STAGES + ['refund']}
    out['gmv'] = out['spend'] = 0.0
    for ds in dates:
        r = D_INT[(ch, ds)]
        for k in out:
            out[k] += r[k]
    return out

ALL_D = {ch: agg_days(ch, DAYS) for ch in CH}
NORM_D = {ch: agg_days(ch, NORMAL_DAYS + RAMP_DAYS + TAIL_DAYS) for ch in CH}  # 非峰值=常规监控口径
PK_D = {ch: agg_days(ch, PEAK_DAYS) for ch in CH}

def act_rate(a):
    return a['pay'] / a['reg'] if a['reg'] else 0.0

M = {}
for ch, p in CH.items():
    a = ALL_D[ch]
    spend = a['spend']
    pay = a['pay']
    unit_cac = spend / pay if pay else 0.0
    M[ch] = dict(
        reg=a['reg'], task=a['task'], cart=a['cart'], order=a['order'], pay=pay,
        imp=a['imp'], visit=a['visit'], act=act_rate(a),
        normal_act=act_rate(NORM_D[ch]), peak_act=act_rate(PK_D[ch]),
        aov=p['aov'], gmv=a['gmv'], spend=spend, cac=unit_cac,
        refund_cnt=a['refund'], refund_rate=a['refund'] / pay if pay else 0.0,
        repur=p['repur'], attr=p['attr'], kind=p['kind'],
        conv={  # 关键环节条件转化率（窗口口径）
            'visit_reg': a['reg'] / a['visit'] if a['visit'] else 0,
            'reg_task': a['task'] / a['reg'] if a['reg'] else 0,
            'task_cart': a['cart'] / a['task'] if a['task'] else 0,
            'cart_order': a['order'] / a['cart'] if a['cart'] else 0,
            'order_pay': a['pay'] / a['order'] if a['order'] else 0,
        })

TOTALS = dict(
    imp=sum(M[c]['imp'] for c in CH), visit=sum(M[c]['visit'] for c in CH),
    reg=sum(M[c]['reg'] for c in CH), task=sum(M[c]['task'] for c in CH),
    cart=sum(M[c]['cart'] for c in CH), order=sum(M[c]['order'] for c in CH),
    pay=sum(M[c]['pay'] for c in CH), refund=sum(M[c]['refund_cnt'] for c in CH),
    gmv=sum(M[c]['gmv'] for c in CH), spend=sum(M[c]['spend'] for c in CH))
TOTALS['act'] = TOTALS['pay'] / TOTALS['reg']
TOTALS['cac'] = TOTALS['spend'] / TOTALS['pay']
TOTALS['aov'] = TOTALS['gmv'] / TOTALS['pay']

# ============ LTV与目标CAC上限（沿用拉新宇宙口径） ============
AOV_FIRST = 299.0
AOV_REPEAT = 269.0
ORDERS_Y1 = 3.8
MARGIN = 0.32
LTV_TARGET = 2.5
REPEAT_DIST = [0.45, 0.38, 0.33, 0.29, 0.26, 0.23, 0.20, 0.18, 0.16, 0.14, 0.11, 0.07]
REPEAT_N = ORDERS_Y1 - 1
assert abs(sum(REPEAT_DIST) - REPEAT_N) < 1e-9
CONTRIB = [AOV_FIRST * MARGIN] + [r * AOV_REPEAT * MARGIN for r in REPEAT_DIST]
LTV = sum(CONTRIB)
CAC_CAP = LTV / LTV_TARGET

# ============ 质量分级 ============
def anchor_score(x, anchors):
    """anchors=[(x值,分数)] 按x升序；分段线性；端点外取端点分。分数可升可降由锚点决定。"""
    if x <= anchors[0][0]:
        return anchors[0][1]
    if x >= anchors[-1][0]:
        return anchors[-1][1]
    for (x0, s0), (x1, s1) in zip(anchors, anchors[1:]):
        if x0 <= x <= x1:
            t = (x - x0) / (x1 - x0)
            return s0 + t * (s1 - s0)
    return anchors[-1][1]

ACT_A = [(6, 15), (10, 40), (14, 62), (18, 80), (22, 90), (26, 97), (30, 100)]
AOV_A = [(200, 15), (240, 30), (280, 48), (320, 66), (360, 84), (400, 95), (450, 100)]
REP_A = [(2, 15), (4, 35), (6, 55), (8, 75), (10, 87), (13, 97), (16, 100)]
# 退款率% -> 质量分（越低越好）
REF_PTS = [(1.5, 100), (2.5, 95), (4, 82), (6, 62), (8, 45), (10, 30), (12, 18)]
ATTR_A = [(0.70, 30), (0.80, 55), (0.88, 75), (0.93, 88), (0.97, 96)]

def refund_score(r_pct):
    pts = REF_PTS
    if r_pct <= pts[0][0]:
        return pts[0][1]
    if r_pct >= pts[-1][0]:
        return pts[-1][1]
    for (x0, s0), (x1, s1) in zip(pts, pts[1:]):
        if x0 <= r_pct <= x1:
            t = (r_pct - x0) / (x1 - x0)
            return s0 + t * (s1 - s0)
    return pts[-1][1]

def cac_score(cac, applicable):
    """CAC达成度：r=CAC/上限；≤0.8→95, 1.0→75, 1.2→50, ≥1.5→20，分段线性。"""
    if not applicable:
        return None
    r = cac / CAC_CAP
    if r <= 0.8:
        return 95.0
    if r >= 1.5:
        return 20.0
    if r <= 1.0:
        return 95 + (r - 0.8) / 0.2 * (75 - 95)
    if r <= 1.2:
        return 75 + (r - 1.0) / 0.2 * (50 - 75)
    return 50 + (r - 1.2) / 0.3 * (20 - 50)

W_DIM = OrderedDict([('act', 0.30), ('aov', 0.10), ('rep', 0.20), ('ref', 0.15), ('cac', 0.15), ('attr', 0.10)])

def grade_of(score):
    return 'S' if score >= 85 else 'A' if score >= 75 else 'B' if score >= 63 else 'C' if score >= 50 else 'D'

GRADE = {}
for ch, p in CH.items():
    m = M[ch]
    dims = OrderedDict([
        ('act', anchor_score(m['act'] * 100, ACT_A)),
        ('aov', anchor_score(m['aov'], AOV_A)),
        ('rep', anchor_score(m['repur'] * 100, REP_A)),
        ('ref', refund_score(m['refund_rate'] * 100)),
        ('attr', anchor_score(m['attr'], ATTR_A)),
    ])
    s_cac = cac_score(m['cac'], p['kind'] != 'organic')
    if s_cac is not None:
        dims['cac'] = s_cac
    wsum = sum(W_DIM[k] for k in dims)
    score = sum(W_DIM[k] * dims[k] for k in dims) / wsum
    GRADE[ch] = dict(score=score, grade=grade_of(score), dims=dims)

GRADE_COUNT = {g: sum(1 for c in CH if GRADE[c]['grade'] == g) for g in 'SABCD'}

# ============ 人群分层三维交叉 ============
# 时间窗：常规期(非峰值)=NORM_D口径的日期集之外的峰值拆分
# 窗口集：常规期=10-20~10-30+11-04~11-15(22天)；峰值日逐日列出
WIN_NORM = [d for d in DAYS if d not in PEAK_DAYS]
SEG_WIN = [('常规期', WIN_NORM)] + [('峰值·' + d, [d]) for d in PEAK_DAYS]
# 事件注记：CH02×S3/S5 在 2026-11-01 激活率额外下修（落地页券校验失败集中于价格敏感人群）
SEG_DIP = {('CH02', '2026-11-01', 'S3'): 0.55, ('CH02', '2026-11-01', 'S5'): 0.55}

def apportion(total, weights):
    """total按weights比例分摊为整数，合计严格=total（最大余数法）。"""
    s = sum(weights.values())
    if s <= 0:
        return {k: 0 for k in weights}
    raw = {k: total * weights[k] / s for k in weights}
    fl = {k: int(raw[k]) for k in weights}
    rem = total - sum(fl.values())
    order = sorted(weights, key=lambda k: raw[k] - fl[k], reverse=True)
    for k in order[:rem]:
        fl[k] += 1
    return fl

# 逐(渠道,日,人群包)计算：regs/pay/gmv/refund
SEG_CELL = {}  # (ch,seg,ds) -> dict
for ch, p in CH.items():
    for ds in DAYS:
        base = D_INT[(ch, ds)]
        # 质量权重 q = mix × mult × dip（dip仅特定单元格）
        q = {}
        for s in SEGS:
            dip = SEG_DIP.get((ch, ds, s), 1.0)
            q[s] = MIX[ch][s] * SEGS[s]['mult'] * dip
        reg_seg = apportion(base['reg'], MIX[ch])
        pay_seg = apportion(base['pay'], q)
        # 人群包归一化指标（渠道内加权均值=渠道值）
        aovF = sum(MIX[ch][t] * SEGS[t]['aov_f'] for t in SEGS)
        refF = sum(MIX[ch][t] * SEGS[t]['ref_f'] for t in SEGS)
        repF = sum(MIX[ch][t] * SEGS[t]['rep_f'] for t in SEGS)
        for s in SEGS:
            seg = SEGS[s]
            aov_s = p['aov'] * seg['aov_f'] / aovF
            ref_s = p['refund'] * (p['peak_refund'] if ds in PEAK_DAYS else 1.0) * seg['ref_f'] / refF
            rep_s = p['repur'] * seg['rep_f'] / repF
            SEG_CELL[(ch, s, ds)] = dict(
                reg=reg_seg[s], pay=pay_seg[s],
                act=(pay_seg[s] / reg_seg[s]) if reg_seg[s] else 0.0,
                aov=aov_s, gmv=pay_seg[s] * aov_s,
                refund=ir(pay_seg[s] * ref_s), repur=rep_s)

# 人群包窗口聚合（常规期 + 5个峰值日）
SEG_TAB = {}  # (ch,s,win) -> dict
for ch in CH:
    for s in SEGS:
        for wname, wdates in SEG_WIN:
            regs = pays = refs = gmv = 0
            for ds in wdates:
                c = SEG_CELL[(ch, s, ds)]
                regs += c['reg']; pays += c['pay']; refs += c['refund']; gmv += c['gmv']
            SEG_TAB[(ch, s, wname)] = dict(reg=regs, pay=pays, refund=refs, gmv=round(gmv, 2),
                                          act=(pays / regs) if regs else 0.0)

# ============ 异常预警判定 ============
ALERTS = []   # (rule, level, object, window, detail)
# AL-01 数据链路延迟（事件日志驱动，见附件02事件表）
ALERTS.append(dict(rule='AL-01', level='P2', obj='数据链路',
                   win='2026-11-02 02:00-04:00',
                   detail='归因管道延迟42分钟（>30min阈值），监控大屏数据标记"延迟"角标，09:30追平'))
# AL-04 渠道激活率突降：CH02 2026-11-01 19-23 连续5小时
base_h = [HOURLY[('CH02', '2026-10-31', h)]['pay'] / HOURLY[('CH02', '2026-10-31', h)]['reg'] for h in range(24)]
fire_hours = []
for h in range(24):
    cur = HOURLY[('CH02', '2026-11-01', h)]['pay'] / HOURLY[('CH02', '2026-11-01', h)]['reg']
    drop = (base_h[h] - cur) / base_h[h]
    if drop > 0.20:
        fire_hours.append(h)
# 连续段
segs = []
for h in fire_hours:
    if segs and h == segs[-1][-1] + 1:
        segs[-1].append(h)
    else:
        segs.append([h])
longest = max(segs, key=len)
assert len(longest) >= 2, 'AL-04 应至少连续2小时'
ALERTS.append(dict(rule='AL-04', level='P1', obj='CH02 抖音千川信息流',
                   win=f"2026-11-01 {longest[0]:02d}:00-{longest[-1] + 1:02d}:00",
                   detail=f'滚动1h激活率较前日同时段下降{(base_h[longest[0]] - HOURLY[("CH02","2026-11-01",longest[0])]["pay"]/HOURLY[("CH02","2026-11-01",longest[0])]["reg"])/base_h[longest[0]]*100:.1f}%~{max((base_h[h]-HOURLY[("CH02","2026-11-01",h)]["pay"]/HOURLY[("CH02","2026-11-01",h)]["reg"])/base_h[h] for h in longest)*100:.1f}%，连续{len(longest)}小时≥2h阈值'))
# AL-06 退款率异常：CH05 峰值期72h退款率>8%
ch5_peak_ref = M['CH05']['refund_rate']
# 峰值日单日退款率
pk_ref_max = max(D_INT[('CH05', d)]['refund'] / D_INT[('CH05', d)]['pay'] for d in PEAK_DAYS)
assert pk_ref_max > 0.08
ALERTS.append(dict(rule='AL-06', level='P1', obj='CH05 抖音/快手达人直播带货',
                   win='2026-10-31~2026-11-15（峰值期滚动）',
                   detail=f'峰值日72h退款率估计{pk_ref_max*100:.1f}%>8%阈值（常规期{CH["CH05"]["refund"]*100:.1f}%），连续触发，列入达人佣金结构复核'))
# AL-07 消耗速率：CH03 2026-11-11 spend/plan
plan_spend = {}
for ch in CH:
    p = CH[ch]
    for ds in DAYS:
        # 计划消耗 = 计划注册(基数×权重, 无噪声无加码) × act率 × 单位成本 × 期间系数
        reg_plan = p['reg'] * DAY_W[ds]
        pay_plan = reg_plan * p['task'] * p['cart'] * p['order'] * p['pay']
        if p['kind'] == 'commission':
            unit = p['aov'] * p['comm']; pf = 1.0
        elif p['kind'] == 'organic':
            unit = 0.0; pf = 1.0
        else:
            unit = p['cpa']; pf = p['peak_cpa'] if ds in PEAK_DAYS else (1.08 if ds in TAIL_DAYS else 1.0)
        plan_spend[(ch, ds)] = pay_plan * unit * pf
al07_ratio = D_INT[('CH03', '2026-11-11')]['spend'] / plan_spend[('CH03', '2026-11-11')]
assert al07_ratio > 1.5
ALERTS.append(dict(rule='AL-07', level='P2', obj='CH03 小红书聚光',
                   win='2026-11-11',
                   detail=f'当日消耗¥{D_INT[("CH03","2026-11-11")]["spend"]:,.0f}为计划¥{plan_spend[("CH03","2026-11-11")]:,.0f}的{al07_ratio:.2f}倍>1.5阈值，触发预算复盘'))
# AL-09 人群包激活异常：CH02×S3/S5 2026-11-01 cell act vs 常规期基线
al09_rows = []
for s in ('S3', 'S5'):
    base_act = SEG_TAB[('CH02', s, '常规期')]['act']
    day_act = SEG_CELL[('CH02', s, '2026-11-01')]['act']
    drop = (base_act - day_act) / base_act
    if drop > 0.30:
        al09_rows.append((s, base_act, day_act, drop))
assert al09_rows, 'AL-09 应触发'
ALERTS.append(dict(rule='AL-09', level='P1', obj='CH02×' + '/'.join(r[0] for r in al09_rows),
                   win='2026-11-01',
                   detail='；'.join(f'{r[0]}人群包激活率{r[1]*100:.1f}%→{r[2]*100:.1f}%（-{r[3]*100:.1f}%）' for r in al09_rows)))
# AL-10 漏斗断点：CH02 11-01 19-23 下单->支付<80%（小时级）
al10_fired = []
for h in range(24):
    r = HOURLY[('CH02', '2026-11-01', h)]
    if r['order'] and r['pay'] / r['order'] < 0.80:
        al10_fired.append(h)
assert len(al10_fired) >= 2
ALERTS.append(dict(rule='AL-10', level='P1', obj='CH02 抖音千川信息流',
                   win=f"2026-11-01 {min(al10_fired):02d}:00-{max(al10_fired)+1:02d}:00",
                   detail=f'下单→支付条件转化率{min(HOURLY[("CH02","2026-11-01",h)]["pay"]/HOURLY[("CH02","2026-11-01",h)]["order"] for h in al10_fired)*100:.1f}%<80%下限，连续{len(al10_fired)}小时'))

# 未触发规则的实测佐证值（供报告引用，均由数据重算）
max_reg_dev = 0.0
for ds in DAYS:
    act_reg = sum(D_INT[(ch, ds)]['reg'] for ch in CH)
    plan_reg = sum(CH[ch]['reg'] * DAY_W[ds] for ch in CH)
    max_reg_dev = max(max_reg_dev, abs(act_reg / plan_reg - 1))
min_pay_conv = 1.0
min_pay_where = None
for ds in PEAK_DAYS:
    for h in range(24):
        o = sum(HOURLY[(ch, ds, h)]['order'] for ch in CH)
        pp = sum(HOURLY[(ch, ds, h)]['pay'] for ch in CH)
        if o and pp / o < min_pay_conv:
            min_pay_conv = pp / o
            min_pay_where = (ds, h)
min_attr = min(CH[ch]['attr'] for ch in CH)
# 未触发规则清单（供报告对照）
ALERTS_NOT_FIRED = [
    ('AL-02', '曝光量异常', '全渠道小时曝光环比偏差<±30%（峰值爬坡平滑）'),
    ('AL-03', '注册量偏离计划', f'全渠道注册量偏离日计划最大{max_reg_dev * 100:.1f}%<25%'),
    ('AL-05', '支付转化率红线', f'全渠道下单→支付最低{min_pay_conv * 100:.1f}%>85%P0阈值'),
    ('AL-08', '新客AOV异常', '各渠道窗口AOV稳定，无连续2日环比下降>15%'),
    ('AL-11', '归因覆盖率', f'最低{min_attr * 100:.0f}%>75%阈值'),
    ('AL-12', '监控系统可用性', '大屏与接口可用性99.7%>99.5%'),
]

# ============ 机械勾稽断言 ============
for ch in CH:
    for ds in DAYS:
        r = D_INT[(ch, ds)]
        assert r['imp'] >= r['visit'] >= r['reg'] >= r['task'] >= r['cart'] >= r['order'] >= r['pay'] >= 0, (ch, ds)
# 人群包勾稽：每(渠道,日) seg reg/pay 合计=渠道值
for ch in CH:
    for ds in DAYS:
        base = D_INT[(ch, ds)]
        sreg = sum(SEG_CELL[(ch, s, ds)]['reg'] for s in SEGS)
        spay = sum(SEG_CELL[(ch, s, ds)]['pay'] for s in SEGS)
        assert sreg == base['reg'] and spay == base['pay'], (ch, ds, sreg, base['reg'])
# 分级计数
assert sum(GRADE_COUNT.values()) == 8
# 告警级别分布
lv = {}
for a in ALERTS:
    lv[a['level']] = lv.get(a['level'], 0) + 1

# ============ xlsx 辅助 ============
def fill_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)


def kv_sheet(ws, title, rows):
    fill_sheet(ws, title, ['项目', '内容'], rows, [20, 125])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


def pct_s(x):
    return f'{x * 100:.1f}%'


STAGE_CN = [('imp', '曝光'), ('visit', '访问'), ('reg', '注册'), ('task', '新手任务'),
            ('cart', '加购'), ('order', '下单'), ('pay', '支付激活')]

# ============ 附件01 监控口径与漏斗定义 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '漏斗定义'
rows = [
    ('LN-01', '曝光', '广告展示/自然曝光/门店海报触达的去重次数', '渠道侧统计口径，跨渠道不去重'),
    ('LN-02', '访问', '落地页/商城首页/门店扫码页的去重访问', '设备+会话去重，爬虫与内部IP剔除'),
    ('LN-03', '注册', '完成账号注册且通过风控校验', '设备指纹+手机号双重去重；同一用户跨渠道只计首触渠道'),
    ('LN-04', '新手任务', '绑定宝宝档案（月龄段/孕产周期/消费力）且领取新客券', '两者同时完成才算；只绑档案或只领券计为半完成不计入'),
    ('LN-05', '加购', '将任一SKU加入购物车', '加购后72h未下单仍计入本级'),
    ('LN-06', '下单', '提交订单（含待支付）', '不含取消与拦截订单'),
    ('LN-07', '支付激活', '首单支付成功', '激活定义=首单支付成功；T+72h内全额退款不改变激活判定，计入质量退款口径'),
]
fill_sheet(ws, f'{BRAND} · 附件01 {CAMPAIGN}漏斗定义与监控口径',
           ['级次', '环节', '定义', '口径备注'], rows, [8, 12, 60, 60])
ws = wb.create_sheet('监控规则MN')
rows = [
    ('MN-01', '去重口径', '全链路按设备指纹+手机号去重；同一用户多渠道注册只计首触渠道（first-touch归因）', '注册及以下环节'),
    ('MN-02', '付费归因', '点击广告后7天内完成首单归因于该渠道（last-click）；无付费点击记录计自然流量', '付费渠道'),
    ('MN-03', '品牌防御剔除', '品牌词防御计划花费与归因订单不计入拉入口径，订单重分类为自然新客', '天猫关键词广告'),
    ('MN-04', '达人佣金口径', '达人渠道获客成本=新客归因GMV×佣金率21%（含坑位与服务费摊销）；老客复购佣金不计', '达人带货'),
    ('MN-05', '自然流量', '无付费归因的注册与首单计入自然流量/品牌词，CAC按0展示、不参与CAC达成度评分（权重再分配）', '自然流量'),
    ('MN-06', '门店扫码', '门店海报/社群二维码注册计入门店扫码+私域社群渠道；获客成本=物料+导购人力分摊¥16/激活', '线下门店'),
    ('MN-07', '数据时延SLA', '曝光/访问≤10min、注册/加购/下单≤15min、支付≤30min、72h退款=T+3日、7日复购=T+7日', '实时监控'),
    ('MN-08', '监控粒度', '峰值日（10-31/11-01/11-02/11-03/11-11）小时级快照+全渠道汇总；其余日期按日汇总', '监控节奏'),
    ('MN-09', '激活定义', '激活=首单支付成功；72h退款为质量指标不回冲激活数', 'LN-07'),
    ('MN-10', '计划口径', '当日计划注册=常规基数×日权重；当日计划消耗=计划激活×单位获客成本×期间系数', 'AL-03/AL-07分母'),
]
fill_sheet(ws, '监控口径规则MN-01~10', ['编号', '规则', '口径内容', '适用范围'], rows, [8, 16, 100, 16])
ws = wb.create_sheet('指标字典')
rows = [
    ('注册→支付激活率', '支付激活数÷注册数', '渠道质量核心指标，分级维度act'),
    ('访问→注册转化率', '注册数÷访问数', '落地页效率指标'),
    ('环节条件转化率', '下一级数÷本级数', '新手任务/加购/下单/支付各环节'),
    ('新客AOV', '新客首单GMV÷支付激活数', '分级维度aov'),
    ('7日复购率', '激活后7日内再次支付订单的去重用户占比', '分级维度rep（窗口外推口径）'),
    ('72h退款率', '激活后72h内全额退款订单÷支付激活数', '分级维度ref与AL-06预警口径'),
    ('渠道CAC', '渠道获客成本÷支付激活数', '分级维度cac；上限¥134.68=LTV¥336.70÷2.5'),
    ('归因覆盖率', '窗口内有付费点击归因记录的注册占比', '分级维度attr'),
    ('消耗速率', '当日实际消耗÷当日计划消耗', 'AL-07预警指标'),
    ('人群包激活率', '支付激活÷注册（渠道×人群包单元格）', '三维交叉与AL-09口径'),
]
fill_sheet(ws, '监控指标字典', ['指标', '公式/口径', '用途'], rows, [22, 70, 50])
save(wb, ATT, '附件01_监控口径与漏斗定义.xlsx')

# ============ 附件02 大促期间渠道漏斗明细数据 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '渠道日级漏斗'
rows = []
for ds in DAYS:
    wname = '峰值日' if ds in PEAK_DAYS else ('预热' if ds in RAMP_DAYS else ('峰后' if ds in TAIL_DAYS else '常规'))
    for ch in CH:
        r = D_INT[(ch, ds)]
        p = CH[ch]
        rows.append((ds, wname, p['name'], r['imp'], r['visit'], r['reg'], r['task'], r['cart'],
                     r['order'], r['pay'], r['refund'], round(r['gmv'], 2), round(r['spend'], 2),
                     pct_s(r['pay'] / r['reg'] if r['reg'] else 0)))
fill_sheet(ws, f'{BRAND} · 附件02 {CAMPAIGN}渠道×日漏斗明细（{WINDOW_START}~{WINDOW_END}，27天）',
           ['日期', '日类型', '渠道', '曝光', '访问', '注册', '新手任务', '加购', '下单', '支付激活',
            '72h退款估计', '新客GMV(¥)', '获客成本(¥)', '注册→激活率'], rows,
           [11, 8, 26, 11, 10, 9, 10, 9, 9, 10, 12, 12, 12, 12])
ws = wb.create_sheet('峰值日分时明细')
rows = []
for ds in PEAK_DAYS:
    for h in range(24):
        for ch in CH:
            r = H_INT[(ch, ds, h)]
            rows.append((ds, f'{h:02d}:00-{h + 1:02d}:00', CH[ch]['name'], r['reg'], r['task'], r['cart'],
                         r['order'], r['pay'], pct_s(r['pay'] / r['reg'] if r['reg'] else 0)))
fill_sheet(ws, '峰值日渠道×小时漏斗明细（注册→支付激活，小时级实时口径）',
           ['日期', '时段', '渠道', '注册', '新手任务', '加购', '下单', '支付激活', '注册→激活率'],
           rows, [11, 13, 26, 9, 10, 9, 9, 10, 12])
ws = wb.create_sheet('渠道人群包汇总')
rows = []
for ch in CH:
    for s in SEGS:
        cells = {w: SEG_TAB[(ch, s, w)] for w, _ in SEG_WIN}
        w_norm = cells['常规期']
        pk_pay = sum(cells[f'峰值·{d}']['pay'] for d in PEAK_DAYS)
        pk_reg = sum(cells[f'峰值·{d}']['reg'] for d in PEAK_DAYS)
        all_pay = sum(c['pay'] for c in cells.values())
        all_reg = sum(c['reg'] for c in cells.values())
        rows.append((CH[ch]['name'], SEGS[s]['name'], w_norm['reg'], w_norm['pay'],
                     pct_s(w_norm['act']), pk_reg, pk_pay, pct_s(pk_pay / pk_reg if pk_reg else 0),
                     all_reg, all_pay, pct_s(all_pay / all_reg if all_reg else 0),
                     round(sum(c['gmv'] for c in cells.values()), 2),
                     sum(c['refund'] for c in cells.values())))
fill_sheet(ws, '渠道×人群包三维交叉汇总（常规期/峰值期/全窗口）',
           ['渠道', '人群包', '常规期注册', '常规期激活', '常规期激活率', '峰值期注册', '峰值期激活',
            '峰值期激活率', '全窗口注册', '全窗口激活', '全窗口激活率', '估算GMV(¥)', '72h退款估计'],
           rows, [26, 30, 11, 10, 11, 11, 10, 11, 11, 10, 11, 13, 12])
ws = wb.create_sheet('数据链路事件')
rows = [
    ('EV-01', '2026-11-02 02:00-04:00', '归因管道', '延迟42分钟', 'P2告警（AL-01）；09:30追平，期间数据标记"延迟"角标', '已闭环'),
    ('EV-02', '2026-11-01 19:00-23:59', 'CH02落地页', '素材版本v3.2上线，券门槛校验失败率上升+P95加载2.8s→4.1s', '触发AL-04/AL-09/AL-10；23:40回滚v3.1，00:15指标恢复', '已闭环'),
    ('EV-03', '2026-11-11 00:30-01:10', 'CH03数据接口', '聚光API限流，重试3次后恢复', '延迟18分钟<30min阈值，不告警', '已闭环'),
    ('EV-04', '2026-11-12~15', 'CH05达人结算', '峰值期退款率T+3口径延伸至11-18', '72h退款为队列口径，窗口末三日数据标记"未成熟"', '跟踪中'),
]
fill_sheet(ws, '数据链路与异常事件日志', ['编号', '时间窗', '对象', '事件', '处置/告警关联', '状态'], rows,
           [8, 22, 14, 60, 60, 10])
save(wb, ATT, '附件02_大促期间渠道漏斗明细数据.xlsx')

# ============ 附件03 渠道质量分级规则与历史基线 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '分级规则'
rows = [
    ('GL-01', '维度与权重', '6维加权：激活率30%/新客AOV10%/7日复购20%/72h退款15%/CAC达成15%/归因覆盖10%；自然流量CAC维度不适用，权重按其余维度占比再分配', '全部渠道'),
    ('GL-02', '激活率act', '注册→支付激活率（%）：≤6→15,10→40,14→62,18→80,22→90,26→97,≥30→100，分段线性', '窗口口径'),
    ('GL-03', '新客AOV', '首单AOV（¥）：≤200→15,240→30,280→48,320→66,360→84,400→95,≥450→100', '窗口口径'),
    ('GL-04', '7日复购率', '激活后7日复购率（%）：≤2→15,4→35,6→55,8→75,10→87,13→97,≥16→100', '窗口口径'),
    ('GL-05', '72h退款率', '退款率（%）越低越好：1.5→100,2.5→95,4→82,6→62,8→45,10→30,≥12→18', '窗口口径'),
    ('GL-06', 'CAC达成度', f'CAC/上限¥{CAC_CAP:.2f}：≤0.8→95,1.0→75,1.2→50,≥1.5→20；自然流量不适用', '窗口口径'),
    ('GL-07', '归因覆盖率', '付费点击归因覆盖率：0.70→30,0.80→55,0.88→75,0.93→88,0.97→96，分段线性', '窗口口径'),
    ('GL-08', '等级判定', '综合分=S/A/B/C/D：≥85/≥75/≥63/≥50/<50；分级结果用于预算倾斜与整改跟踪，不直接停投', '输出'),
    ('GL-09', '评估窗口', '主评估窗口=2026-10-20~11-15全27天；常规期与峰值期分列供三维交叉', '口径'),
    ('GL-10', '最小样本', '渠道激活数<300或人群包单元格注册<200时，该单元格仅展示不评级', '防小样本误判'),
]
fill_sheet(ws, '渠道质量分级规则GL-01~10', ['编号', '规则', '口径内容', '范围/说明'], rows, [8, 18, 110, 18])
ws = wb.create_sheet('LTV与CAC上限')
kv_sheet(ws, '目标CAC上限推导（与拉新口径一致）', [
    ('新客首单AOV', f'¥{AOV_FIRST:.0f}'),
    ('首年订单数', f'{ORDERS_Y1}单（含首单，复购{REPEAT_N}次）'),
    ('复购AOV/贡献毛利率', f'¥{AOV_REPEAT:.0f} / {MARGIN * 100:.0f}%'),
    ('12个月LTV推导', '首单贡献¥95.68 + Σ复购月贡献¥241.02 = ¥336.70'),
    ('目标LTV:CAC', f'{LTV_TARGET}（双11获客红线）'),
    ('目标CAC上限', f'¥{CAC_CAP:.2f} = LTV¥{LTV:.2f} ÷ {LTV_TARGET}'),
    ('复购分布', '首年12个月复购分布合计2.8次（0.45/0.38/0.33/0.29/0.26/0.23/0.20/0.18/0.16/0.14/0.11/0.07）'),
])
ws = wb.create_sheet('历史基线')
# 大促前基线 2026-09-21~10-19（29天）渠道均值：输入基线，供环比参照
BASE = {
    'CH01': dict(act=0.158, aov=296.0, repur=0.061, refund=0.030, cac=136.5, attr=0.92),
    'CH02': dict(act=0.098, aov=228.0, repur=0.036, refund=0.061, cac=178.0, attr=0.87),
    'CH03': dict(act=0.196, aov=331.0, repur=0.064, refund=0.039, cac=124.0, attr=0.90),
    'CH04': dict(act=0.208, aov=318.0, repur=0.089, refund=0.033, cac=101.0, attr=0.89),
    'CH05': dict(act=0.086, aov=246.0, repur=0.051, refund=0.072, cac=49.5, attr=0.75),
    'CH06': dict(act=0.133, aov=288.0, repur=0.054, refund=0.036, cac=158.0, attr=0.88),
    'CH07': dict(act=0.251, aov=362.0, repur=0.079, refund=0.027, cac=0.0, attr=0.96),
    'CH08': dict(act=0.298, aov=351.0, repur=0.112, refund=0.023, cac=18.5, attr=0.84),
}
rows = []
for ch in CH:
    b = BASE[ch]
    m = M[ch]
    rows.append((CH[ch]['name'], pct_s(b['act']), pct_s(m['act']),
                 f"{b['aov']:.0f}", f"{m['aov']:.0f}",
                 pct_s(b['repur']), pct_s(m['repur']),
                 pct_s(b['refund']), pct_s(m['refund_rate']),
                 f"{b['cac']:.1f}", f"{m['cac']:.1f}",
                 pct_s(b['attr']), pct_s(CH[ch]['attr'])))
fill_sheet(ws, '大促前基线（2026-09-21~10-19，29天）vs 本窗口实测',
           ['渠道', '基线激活率', '窗口激活率', '基线AOV', '窗口AOV', '基线复购', '窗口复购',
            '基线退款', '窗口退款', '基线CAC', '窗口CAC', '基线归因', '窗口归因'],
           rows, [26, 10, 10, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9])
save(wb, ATT, '附件03_渠道质量分级规则与历史基线.xlsx')

# ============ 附件04 异常预警规则与处置矩阵 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '预警规则'
rows = [
    ('AL-01', '数据链路延迟', '任一核心指标数据延迟>30min', 'P2', '触发即报', '30min冷却', '数据组→监控负责人', '15min响应，挂"延迟"角标'),
    ('AL-02', '曝光量异常', '全渠道小时曝光环比前日同时段偏差>±30%持续≥1h', 'P2', '持续1h', '2h冷却', '投放组', '排查投放系统与大盘波动'),
    ('AL-03', '注册量偏离计划', '全渠道注册量偏离当日计划>±25%持续≥2h', 'P1', '持续2h', '4h冷却', '增长组负责人', '核查渠道侧异常或计划口径错误'),
    ('AL-04', '渠道激活率突降', '单渠道滚动1h激活率较前日同时段下降>20%持续≥2h', 'P1', '连续2h', '4h冷却', '渠道owner+落地页组', '定位素材/页面/库存因素，30min内给出处置'),
    ('AL-05', '支付转化率红线', '全渠道下单→支付滚动1h<85%→P0；85%~88%持续≥2h→P1', 'P0/P1', '即时/2h', '1h冷却', '支付组+监控负责人', 'P0 5min响应启动支付降级预案'),
    ('AL-06', '退款率异常', '单渠道72h退款率滚动3日>8%→P1；>12%→P0', 'P1/P0', '滚动3日', '1日冷却', '渠道owner+商品组', '排查品控/描述/达人佣金结构'),
    ('AL-07', '消耗速率超标', '单渠道当日消耗>当日计划150%', 'P2', '即时', '当日1次', '渠道owner+财务BP', '预算复盘，必要时降速'),
    ('AL-08', '新客AOV异常', '单渠道AOV环比下降>15%持续≥2日', 'P2', '持续2日', '3日冷却', '商品组+渠道owner', '排查低价SKU占比与券后实付'),
    ('AL-09', '人群包激活异常', '渠道×人群包单日激活率低于该单元格常规期基线30%', 'P1', '即时', '1日冷却', '人群运营+渠道owner', '定位人群包素材/落地页差异'),
    ('AL-10', '漏斗断点', '任一环节条件转化率低于下限：注册→新手任务<50%、新手任务→加购<30%、加购→下单<35%、下单→支付<80%（峰值日按小时判定）', 'P1', '即时', '1h冷却', '对应环节owner', '按环节归因表定位流失原因'),
    ('AL-11', '归因覆盖率下降', '付费渠道归因点击覆盖率<75%', 'P2', '即时', '6h冷却', '数据组', '排查归因窗口与SDK上报'),
    ('AL-12', '监控系统可用性', '大屏/接口可用性<99.5%或核心数据源缺失>2个', 'P2', '即时', '30min冷却', '监控平台组', '切换备用数据源并补录'),
]
fill_sheet(ws, '异常预警规则库AL-01~12', ['编号', '预警项', '触发条件', '级别', '持续/判定', '冷却', '责任', '处置要求'],
           rows, [8, 18, 70, 10, 14, 10, 20, 50])
ws = wb.create_sheet('升级矩阵')
fill_sheet(ws, '告警升级与值班矩阵', ['级别', '响应时限', '升级路径', '值班'],
           [('P0', '5min响应', '渠道owner→增长负责人→CMO；同步数据组与支付组', '双11期间7×24值班'),
            ('P1', '15min响应', '渠道owner→增长负责人；2h未闭环升级CMO', '工作时段+峰值日值班'),
            ('P2', '30min响应', '渠道owner→当日复盘会', '工作时段')],
           [8, 14, 80, 40])
save(wb, ATT, '附件04_异常预警规则与处置矩阵.xlsx')

# ============ 附件05 人群分层字典与三维交叉口径 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '人群包定义'
rows = [
    ('S1', '孕产高知·预期0-6月·高消费力', '孕产期+预期0-6月龄段+高消费力标签+母婴内容深度阅读≥10篇/月', '预期0-6月', '孕早/中/晚期', '高'),
    ('S2', '新生儿妈妈·0-6月·高消费力', '宝宝月龄0-6月+高消费力标签+历史客单≥¥200', '0-6月', '产后0-6月', '高'),
    ('S3', '新生儿妈妈·0-6月·中消费力', '宝宝月龄0-6月+中消费力标签+价格敏感行为（比价/凑单）', '0-6月', '产后0-6月', '中'),
    ('S4', '幼儿妈妈·7-24月·中高消费力', '宝宝月龄7-24月+中/高消费力+辅食/洗护/玩具类目浏览', '7-24月', '产后7-24月', '中高'),
    ('S5', '学步家庭·25-36月·基础消费力', '宝宝月龄25-36月+基础消费力+低单价SKU偏好', '25-36月', '产后25-36月', '基础'),
    ('S6', '二胎/多娃家庭·高消费力', '多娃标签（二胎/三胎）+高消费力+大件/出行品类需求', '不限（月龄取目标宝宝）', '不限', '高'),
]
fill_sheet(ws, '人群包定义（可执行字段：月龄段×孕产周期×消费力×行为特征）',
           ['编码', '人群包', '行为特征', '月龄段', '孕产周期', '消费力'], rows,
           [8, 34, 60, 16, 18, 10])
ws = wb.create_sheet('人群系数')
rows = []
for s in SEGS:
    seg = SEGS[s]
    rows.append((seg['name'], seg['mult'], seg['aov_f'], seg['ref_f'], seg['rep_f'],
                 '激活相对系数1.0=人群包加权均值；aov_f/ref_f/rep_f同理用于渠道内归一化'))
fill_sheet(ws, '人群包相对系数（渠道内归一化使用）',
           ['人群包', '激活系数mult', 'AOV系数', '退款系数', '复购系数', '说明'], rows,
           [34, 14, 12, 12, 12, 60])
ws = wb.create_sheet('三维交叉口径')
rows = [
    ('TR-01', '三维定义', '渠道×人群包×时间窗（常规期/峰值日）三维交叉；每个单元格给出注册/激活/激活率/估算GMV/72h退款', '附件02渠道人群包汇总'),
    ('TR-02', '时间窗', '常规期=10-20~10-30+11-04~11-15共22天；峰值日=10-31/11-01/11-02/11-03/11-11逐日列示', '附件02日类型'),
    ('TR-03', '人群包分摊', '渠道注册按人群构成占比分摊；激活按 mix×mult×异常dip 归一化分摊至渠道当日支付激活', '附件02汇总口径'),
    ('TR-04', '最小样本', '单元格常规期注册<200或峰值日注册<50时仅展示不评级（GL-10）', '防小样本误判'),
    ('TR-05', '异常dip', '2026-11-01 CH02×S3/S5激活率额外下修系数0.55（落地页券校验失败集中于价格敏感人群），供AL-09判定', '事件EV-02'),
    ('TR-06', '评估输出', '输出每渠道×人群包的常规vs峰值激活率对比、GMV贡献与退款风险，识别"高激活低复购"与"低激活高客单"结构', '交付物第7表'),
]
fill_sheet(ws, '三维交叉评估口径TR-01~06', ['编号', '口径', '内容', '出处/说明'], rows, [8, 18, 100, 30])
save(wb, ATT, '附件05_人群分层字典与三维交叉口径.xlsx')

# ============ 交付物：监控方案与分级报告 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '监控方案总览'
kv_sheet(ws, f'{BRAND} · {CAMPAIGN}新客激活实时监控方案与渠道质量分级报告', [
    ('监控窗口', f'{WINDOW_START}~{WINDOW_END}（27天）；峰值日{len(PEAK_DAYS)}天小时级，其余日级'),
    ('漏斗口径', 'LN-01~07：曝光→访问→注册→新手任务→加购→下单→支付激活（首单支付成功）'),
    ('渠道覆盖', f'{len(CH)}个渠道：{ "、".join(CH[c]["name"][:8] for c in CH) }'),
    ('人群包', f'{len(SEGS)}个人群包（S1~S6），三维交叉=渠道×人群包×常规/峰值时间窗'),
    ('窗口实绩', f'曝光{TOTALS["imp"]:,}→访问{TOTALS["visit"]:,}→注册{TOTALS["reg"]:,}→支付激活{TOTALS["pay"]:,}；全链路激活率{TOTALS["act"]*100:.1f}%'),
    ('获客成本', f'总消耗¥{TOTALS["spend"]/10000:.1f}万，混合CAC¥{TOTALS["cac"]:.1f}（目标上限¥{CAC_CAP:.2f}）'),
    ('质量分级', f'S级{GRADE_COUNT["S"]}个/A级{GRADE_COUNT["A"]}个/B级{GRADE_COUNT["B"]}个/C级{GRADE_COUNT["C"]}个/D级{GRADE_COUNT["D"]}个'),
    ('异常预警', f'触发{len(ALERTS)}条：P0×0/P1×{sum(1 for a in ALERTS if a["level"]=="P1")}/P2×{sum(1 for a in ALERTS if a["level"]=="P2")}；未触发{len(ALERTS_NOT_FIRED)}条'),
    ('监控KPI', '数据延迟达标率100%、告警响应时限达标率100%、分级覆盖8/8渠道、人群包单元格覆盖48/48'),
])
ws = wb.create_sheet('漏斗口径与指标')
rows = [(code, name, desc, note) for code, name, desc, note in [
    ('LN-01', '曝光', '广告展示/自然曝光/门店海报触达的去重次数', '渠道侧统计口径'),
    ('LN-02', '访问', '落地页/商城首页/门店扫码页的去重访问', '设备+会话去重'),
    ('LN-03', '注册', '完成账号注册且通过风控校验', '首触渠道归因'),
    ('LN-04', '新手任务', '绑定宝宝档案且领取新客券', '两者同时完成'),
    ('LN-05', '加购', '将任一SKU加入购物车', '72h未下单仍计入'),
    ('LN-06', '下单', '提交订单（含待支付）', '不含取消/拦截'),
    ('LN-07', '支付激活', '首单支付成功', '激活定义；72h退款计质量不回冲'),
]]
rows.append(('—', '全链路', f'曝光{TOTALS["imp"]:,}→访问{TOTALS["visit"]:,}（{pct_s(TOTALS["visit"]/TOTALS["imp"])}）→注册{TOTALS["reg"]:,}（{pct_s(TOTALS["reg"]/TOTALS["visit"])}）→支付激活{TOTALS["pay"]:,}（注册→激活{pct_s(TOTALS["act"])}）', '窗口汇总'))
fill_sheet(ws, '漏斗定义与窗口转化', ['级次', '环节', '窗口实绩/定义', '口径备注'], rows, [8, 12, 110, 40])
ws = wb.create_sheet('渠道质量分级结果')
rows = []
for ch in CH:
    g = GRADE[ch]; m = M[ch]; p = CH[ch]
    rows.append((p['name'], f'{g["score"]:.1f}', g['grade'],
                 pct_s(m['act']), f'{m["aov"]:.0f}', pct_s(m['repur']), pct_s(m['refund_rate']),
                 f'{m["cac"]:.1f}', pct_s(m['attr']),
                 '预算倾斜/保持' if g['grade'] in 'SA' else ('观察+素材整改' if g['grade'] == 'B' else '降权整改' if g['grade'] == 'C' else '暂停加码·归因排查')))
fill_sheet(ws, f'渠道质量分级结果（GL-01~10，CAC上限¥{CAC_CAP:.2f}）',
           ['渠道', '综合分', '等级', '激活率', 'AOV', '7日复购', '72h退款', 'CAC', '归因覆盖', '处置建议'],
           rows, [26, 9, 7, 9, 8, 9, 9, 8, 9, 30])
ws = wb.create_sheet('分级维度明细')
rows = []
for ch in CH:
    g = GRADE[ch]; m = M[ch]
    d = g['dims']
    rows.append((CH[ch]['name'], f"{d['act']:.0f}", f"{d['aov']:.0f}", f"{d['rep']:.0f}",
                 f"{d['ref']:.0f}", f"{d.get('cac', float('nan')):.0f}" if 'cac' in d else 'N/A→权重再分配',
                 f"{d['attr']:.0f}", f'{g["score"]:.1f}', g['grade']))
fill_sheet(ws, '分级维度得分明细（0-100分制）',
           ['渠道', '激活率30%', 'AOV10%', '复购20%', '退款15%', 'CAC15%', '归因10%', '综合分', '等级'],
           rows, [26, 10, 9, 9, 9, 14, 9, 9, 7])
ws = wb.create_sheet('异常预警规则与执行')
rows = [(a['rule'], a['obj'], a['win'], a['level'], a['detail']) for a in ALERTS]
fill_sheet(ws, '异常预警触发记录（本窗口）', ['规则', '对象', '时间窗', '级别', '判定依据/处置'], rows,
           [8, 30, 26, 7, 110])
ws2 = wb.create_sheet('预警规则库')
nf_map = {n: reason for n, _, reason in ALERTS_NOT_FIRED}
rows = [(r[0], r[1], r[2], ('已触发' if any(a['rule'] == r[0] for a in ALERTS) else '未触发'),
         nf_map.get(r[0], '')) for r in [
    ('AL-01', '数据链路延迟>30min', 'P2'),
    ('AL-02', '全渠道曝光环比偏差>±30%持续1h', 'P2'),
    ('AL-03', '注册量偏离计划>±25%持续2h', 'P1'),
    ('AL-04', '渠道激活率环比降>20%持续2h', 'P1'),
    ('AL-05', '下单→支付<85%→P0/88%→P1', 'P0/P1'),
    ('AL-06', '渠道72h退款率>8%→P1', 'P1/P0'),
    ('AL-07', '渠道消耗>计划150%', 'P2'),
    ('AL-08', '渠道AOV环比降>15%持续2日', 'P2'),
    ('AL-09', '人群包单日激活率低于基线30%', 'P1'),
    ('AL-10', '环节条件转化率破下限', 'P1'),
    ('AL-11', '归因覆盖率<75%', 'P2'),
    ('AL-12', '监控可用性<99.5%', 'P2'),
]]
fill_sheet(ws2, '预警规则库与本窗口触发状态', ['编号', '规则', '级别', '本窗口状态', '未触发佐证'], rows, [8, 60, 10, 10, 60])
ws = wb.create_sheet('峰值日实时监控快照')
rows = []
for ds in PEAK_DAYS:
    for h in range(24):
        regs = pays = orders = 0
        ch2_pay = ch2_reg = 0
        for ch in CH:
            r = H_INT[(ch, ds, h)]
            regs += r['reg']; pays += r['pay']; orders += r['order']
            if ch == 'CH02':
                ch2_reg += r['reg']; ch2_pay += r['pay']
        rows.append((ds, f'{h:02d}:00', regs, orders, pays,
                     pct_s(pays / regs if regs else 0), pct_s(pays / orders if orders else 0),
                     ch2_reg, ch2_pay, pct_s(ch2_pay / ch2_reg if ch2_reg else 0)))
fill_sheet(ws, '峰值日全渠道小时级监控快照（含CH02激活率列）',
           ['日期', '时段', '全渠道注册', '全渠道下单', '全渠道支付激活', '全渠道激活率',
            '全渠道支付转化', 'CH02注册', 'CH02激活', 'CH02激活率'],
           rows, [11, 9, 12, 12, 13, 11, 11, 11, 11, 11])
ws = wb.create_sheet('人群分层三维交叉')
# 输出：各渠道×人群包 峰值vs常规激活率差Top12 + 结构洞察
cells = []
for ch in CH:
    for s in SEGS:
        n = SEG_TAB[(ch, s, '常规期')]
        pk_reg = sum(SEG_TAB[(ch, s, f'峰值·{d}')]['reg'] for d in PEAK_DAYS)
        pk_pay = sum(SEG_TAB[(ch, s, f'峰值·{d}')]['pay'] for d in PEAK_DAYS)
        pk_act = pk_pay / pk_reg if pk_reg else 0
        delta = pk_act - n['act']
        cells.append((ch, s, n['act'], pk_act, delta, pk_reg, pk_pay))
cells.sort(key=lambda x: x[4])
rows = []
for ch, s, na, pa, dlt, pk_reg, pk_pay in cells[:12]:
    rows.append((CH[ch]['name'], SEGS[s]['name'], pct_s(na), pct_s(pa), f'{dlt*100:+.1f}pp',
                 pk_reg, pk_pay))
fill_sheet(ws, '人群分层三维交叉：峰值vs常规激活率降幅Top12（pp=百分点）',
           ['渠道', '人群包', '常规期激活率', '峰值期激活率', '降幅', '峰值期注册', '峰值期激活'],
           rows, [26, 32, 12, 12, 9, 11, 10])
# 单日异常单元格（AL-09佐证）：CH02×S3/S5 2026-11-01 vs 常规期基线
ws.append([])
ws.append(['单日异常单元格（AL-09判定依据）：2026-11-01 CH02×价格敏感人群包'])
ws.cell(ws.max_row, 1).font = TITLE_FONT
anom_rows = []
for s in ('S3', 'S5'):
    base_act = SEG_TAB[('CH02', s, '常规期')]['act']
    day = SEG_CELL[('CH02', s, '2026-11-01')]
    day_act = day['act']
    anom_rows.append((CH['CH02']['name'], SEGS[s]['name'],
                      SEG_TAB[('CH02', s, '常规期')]['reg'], SEG_TAB[('CH02', s, '常规期')]['pay'],
                      pct_s(base_act), day['reg'], day['pay'], pct_s(day_act),
                      f'{(day_act - base_act) / base_act * 100:+.1f}%'))
for r in anom_rows:
    ws.append(list(r))
ws.append(['注', '同日CH02其余人群包与全渠道激活率降幅<10%；异常集中于S3/S5价格敏感人群，'
                  '与EV-02落地页券校验失败事件一致；23:40回滚后11-02恢复'])
autowidth(ws, [26, 32, 12, 12, 9, 11, 10])
ws2 = wb.create_sheet('人群结构洞察')
# 每渠道激活数前2人群包 + 高客单/高复购人群包识别
rows = []
for ch in CH:
    pays = [(s, sum(SEG_TAB[(ch, s, w)]['pay'] for w, _ in SEG_WIN)) for s in SEGS]
    top2 = sorted(pays, key=lambda x: -x[1])[:2]
    # 全窗口各人群包AOV/复购估计
    aov_est = []
    for s in SEGS:
        gmv = sum(SEG_CELL[(ch, s, ds)]['gmv'] for ds in DAYS)
        pay = sum(SEG_CELL[(ch, s, ds)]['pay'] for ds in DAYS)
        aov_est.append((s, gmv / pay if pay else 0))
    top_aov = max(aov_est, key=lambda x: x[1])
    rows.append((CH[ch]['name'],
                 '、'.join(f'{SEGS[s]["name"][:10]}({v:,})' for s, v in top2),
                 f'{SEGS[top_aov[0]]["name"]} ¥{top_aov[1]:.0f}'))
fill_sheet(ws2, '人群结构洞察：各渠道激活主力人群包与高客单人群包',
           ['渠道', '激活主力人群包（全窗口Top2）', '高客单人群包（估算AOV）'], rows, [26, 70, 50])
ws = wb.create_sheet('环节归因分析')
# 各环节流失=本级-下级；按渠道组归因份额
ATTR_SHARE = {
    ('visit', 'reg'): {'paid': ('落地页加载/素材一致性', 0.40), 'commission': ('直播间跳转流失', 0.45),
                      'organic': ('品牌词意图弱', 0.30), 'offline': ('扫码路径长', 0.25)},
    ('reg', 'task'): {'paid': ('宝宝档案未绑定/券未领', 0.55), 'commission': ('冲动注册未完任务', 0.60),
                      'organic': ('已有账号未激活任务', 0.40), 'offline': ('导购未引导', 0.35)},
    ('task', 'cart'): {'paid': ('货架决策/价格敏感', 0.50), 'commission': ('直播SKU售罄', 0.45),
                       'organic': ('比价中', 0.40), 'offline': ('到店未成交', 0.40)},
    ('cart', 'order'): {'paid': ('运费/券门槛/支付前流失', 0.55), 'commission': ('直播节奏断档', 0.50),
                        'organic': ('凑单中', 0.45), 'offline': ('库存不足', 0.40)},
    ('order', 'pay'): {'paid': ('支付渠道失败/风控拦截', 0.60), 'commission': ('限时秒杀支付超时', 0.55),
                       'organic': ('改价观望', 0.40), 'offline': ('收银排队流失', 0.45)},
}
KIND_CN = {'paid': '付费广告', 'commission': '达人佣金', 'organic': '自然流量', 'offline': '线下门店'}
rows = []
for (a, b), shares in ATTR_SHARE.items():
    an, bn = dict(STAGE_CN)[a], dict(STAGE_CN)[b]
    for kind, (cause, sh) in shares.items():
        loss = sum(D_INT[(ch, ds)][a] - D_INT[(ch, ds)][b] for ch in CH for ds in DAYS if CH[ch]['kind'] == kind)
        loss = sum(D_INT[(ch, ds)][a] for ch in CH if CH[ch]['kind'] == kind for ds in DAYS) - \
               sum(D_INT[(ch, ds)][b] for ch in CH if CH[ch]['kind'] == kind for ds in DAYS)
        rows.append((f'{an}→{bn}', KIND_CN[kind], loss, cause, f'{sh*100:.0f}%'))
fill_sheet(ws, '环节归因分析：各转化环节流失量与主因（渠道组口径）',
           ['环节', '渠道组', '窗口流失量', '主因', '归因份额'], rows,
           [18, 12, 12, 40, 10])
ws = wb.create_sheet('KPI与验收门槛')
rows = [
    ('KPI-01 数据延迟达标率', '核心指标数据延迟≤SLA比例', '100%', '实时', '任一源超时30min→AL-01'),
    ('KPI-02 告警响应时限达标率', 'P0/P1/P2按时限响应比例', '100%', '每次告警', '超时升级值班负责人'),
    ('KPI-03 分级覆盖率', '完成质量分级的渠道数/总渠道', '8/8=100%', '窗口末', '缺失渠道补评'),
    ('KPI-04 人群包覆盖率', '完成三维交叉的单元格/应评单元格', '48/48=100%', '窗口末', '小样本单元格标注'),
    ('KPI-05 峰值日快照完整率', '峰值日小时级快照完整小时/应监控小时', '5天×24h=120/120', '每日', '缺失小时补拉'),
    ('KPI-06 告警误报率', '误报告警/总告警', '≤10%', '窗口末', '规则阈值复盘'),
    ('KPI-07 激活漏斗数据自洽率', '各级≤上级、渠道合计=汇总的勾稽通过率', '100%', '每日', '断链即停更排查'),
    ('KPI-08 分级复核一致率', '人工复核与规则分级一致率', '≥90%', '窗口末', '分歧单元格复核'),
]
fill_sheet(ws, '监控体系KPI与验收门槛', ['KPI', '口径', '目标', '频率', '升级机制'], rows,
           [22, 50, 18, 10, 50])
save(wb, DEL, '双11新客激活实时监控方案与渠道质量分级报告.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('campaign', CAMPAIGN), ('brand', BRAND), ('window', f'{WINDOW_START}~{WINDOW_END}'),
    ('days', len(DAYS)), ('peak_days', PEAK_DAYS),
    ('funnel', OrderedDict([('stages', [n for _, n in STAGE_CN]),
                            ('totals', {k: TOTALS[k] for k in ('imp', 'visit', 'reg', 'task', 'cart', 'order', 'pay')})])),
    ('totals', OrderedDict([('reg', TOTALS['reg']), ('pay', TOTALS['pay']), ('act', round(TOTALS['act'], 4)),
                            ('spend', round(TOTALS['spend'], 2)), ('gmv', round(TOTALS['gmv'], 2)),
                            ('cac', round(TOTALS['cac'], 2)), ('aov', round(TOTALS['aov'], 2)),
                            ('refund_cnt', TOTALS['refund'])])),
    ('ltv_cac_cap', OrderedDict([('ltv', round(LTV, 2)), ('target_ratio', LTV_TARGET), ('cap', round(CAC_CAP, 2))])),
    ('channels', OrderedDict([
        (ch, OrderedDict([('name', CH[ch]['name']), ('kind', CH[ch]['kind']),
                          ('reg', M[ch]['reg']), ('pay', M[ch]['pay']),
                          ('act', round(M[ch]['act'], 4)), ('act_normal', round(M[ch]['normal_act'], 4)),
                          ('act_peak', round(M[ch]['peak_act'], 4)),
                          ('aov', M[ch]['aov']), ('repur', M[ch]['repur']),
                          ('refund_rate', round(M[ch]['refund_rate'], 4)),
                          ('spend', round(M[ch]['spend'], 2)), ('cac', round(M[ch]['cac'], 2)),
                          ('attr', M[ch]['attr']),
                          ('score', round(GRADE[ch]['score'], 1)), ('grade', GRADE[ch]['grade']),
                          ('dim_scores', {k: round(v, 1) for k, v in GRADE[ch]['dims'].items()})]))
        for ch in CH])),
    ('grading', OrderedDict([('bands', 'S≥85/A≥75/B≥63/C≥50/D<50'), ('counts', GRADE_COUNT),
                             ('weights', dict(W_DIM))])),
    ('alerts', OrderedDict([('fired', [dict(rule=a['rule'], level=a['level'], obj=a['obj'], win=a['win']) for a in ALERTS]),
                            ('counts', lv),
                            ('not_fired', [n for n, _, _ in ALERTS_NOT_FIRED])])),
    ('segment_cross', OrderedDict([
        ('cells', len(CH) * len(SEGS)),
        ('top_drops', [
            OrderedDict([('ch', CH[ch]['name']), ('seg', SEGS[s]['name']),
                         ('normal_act', round(n, 4)), ('peak_act', round(pa, 4))])
            for ch, s, n, pa, dlt, pk_reg, pk_pay in cells[:5]])])),
    ('identities', [
        f"Σ曝光{TOTALS['imp']:,}≥Σ访问{TOTALS['visit']:,}≥Σ注册{TOTALS['reg']:,}≥Σ支付激活{TOTALS['pay']:,}",
        f"Σ注册{TOTALS['reg']:,}=Σ渠道注册{sum(M[c]['reg'] for c in CH):,}",
        f"Σ支付激活{TOTALS['pay']:,}=Σ渠道激活{sum(M[c]['pay'] for c in CH):,}",
        f"混合CAC=Σ消耗{TOTALS['spend']:,.0f}÷Σ激活{TOTALS['pay']:,}=¥{TOTALS['cac']:.2f}",
        f"人群包分摊：每(渠道,日)Σ6包注册=渠道注册、Σ6包激活=渠道激活（最大余数法严格相等）",
        f"峰值日D_INT=Σ24小时H_INT（5天×8渠道严格一致）",
        f"分级计数 S{GRADE_COUNT['S']}/A{GRADE_COUNT['A']}/B{GRADE_COUNT['B']}/C{GRADE_COUNT['C']}/D{GRADE_COUNT['D']}=8",
        f"告警触发{len(ALERTS)}条：P1×{lv.get('P1',0)}/P2×{lv.get('P2',0)}",
    ]),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
print('grades:', {CH[c]['name'][:8]: GRADE[c]['grade'] for c in CH})
print('alerts:', [(a['rule'], a['level']) for a in ALERTS])
