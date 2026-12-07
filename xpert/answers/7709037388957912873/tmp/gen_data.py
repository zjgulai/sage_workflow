#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037388957912873 监控新客激活漏斗（P2 meta_hit=false）
# 场景：棉朵BloomBaby 注册→首单激活漏斗日报（报告日2026-04-14）；
# 逐级转化+环节归因+渠道×人群×时间窗三维口径+触达规则监控+CAC/LTV回收链。
# 全部派生数字由本脚本从底账参数重算，不硬编码进 answer.json。
import json
import os
import sys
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
REPORT_DATE = date(2026, 4, 14)
COHORT_START = date(2026, 3, 16)
COHORT_END = date(2026, 4, 7)      # 队列窗末：全部队列在报告日前获得>=7天(T+7)观察期
IMM_START = date(2026, 4, 8)       # 未成熟新增区间（仅注册数，不并入漏斗）
IMM_END = date(2026, 4, 14)

WINDOWS = [
    ('W1', date(2026, 3, 16), date(2026, 3, 22), '第1周（7天，完整周）'),
    ('W2', date(2026, 3, 23), date(2026, 3, 29), '第2周（7天，完整周）'),
    ('W3', date(2026, 3, 30), date(2026, 4, 5), '第3周（7天，完整周）'),
    ('W4', date(2026, 4, 6), date(2026, 4, 7), '第4周（仅2天，不完整周）'),
]

STAGE_NAMES = ['S0注册成功', 'S1资料完善', 'S2加购/收藏', 'S3首单提交', 'S4首单支付', 'S5首单发货']
STAGE_WINDOWS = ['注册当日(T+0)', 'T+1内', 'T+3内', 'T+5内', '下单后72h内(<=T+7)', '支付后48h内发货(<=T+7)']
STAGE_DEFS = [
    '用户在任一渠道完成账号注册（含游客转正）',
    '完善宝宝月龄/孕产期+至少1个兴趣标签，账号状态=已激活',
    '加购或收藏≥1个在售SKU（注册后滚动口径内首次）',
    '提交首笔有效订单（去除测试单/重复单）',
    '首笔订单支付成功（含货到付款确认）',
    '首笔订单发货（履约完成，妥投以物流签收为准）',
]
STAGE_DENO = '该级完成人数 / 上一级完成人数（S0为分母=注册成功数）'

# ============ 渠道底账参数（输入） ============
# rates[k] = S(k)->S(k+1) 级间转化率基准；wd = 周一~周日日注册系数；group = 触达渠道组
CHANNELS = [
    OrderedDict(code='OWN',   name='官方商城APP/小程序', group='自有', target=13200,
                wd=[1.00, 1.00, 1.00, 1.00, 1.00, 1.16, 1.10],
                rates=[0.74, 0.50, 0.42, 0.91, 0.98],
                aov=286.0, rep_rate=0.34, rep_orders=1.50, rep_aov_factor=0.85,
                spend=180000.0),
    OrderedDict(code='TM',    name='天猫旗舰店',        group='平台', target=15600,
                wd=[1.02, 1.01, 1.00, 1.00, 1.01, 1.14, 1.10],
                rates=[0.70, 0.48, 0.38, 0.90, 0.97],
                aov=268.0, rep_rate=0.30, rep_orders=1.40, rep_aov_factor=0.85,
                spend=210000.0),
    OrderedDict(code='JD',    name='京东自营',          group='平台', target=12000,
                wd=[1.03, 1.02, 1.01, 1.00, 1.00, 1.10, 1.06],
                rates=[0.72, 0.52, 0.40, 0.91, 0.98],
                aov=275.0, rep_rate=0.32, rep_orders=1.45, rep_aov_factor=0.85,
                spend=150000.0),
    OrderedDict(code='DY',    name='抖音旗舰店',        group='内容', target=10800,
                wd=[0.92, 0.95, 0.98, 1.00, 1.04, 1.24, 1.20],
                rates=[0.58, 0.46, 0.32, 0.87, 0.96],
                aov=224.0, rep_rate=0.22, rep_orders=1.10, rep_aov_factor=0.80,
                spend=260000.0),
    OrderedDict(code='STORE', name='门店小程序/私域',   group='自有', target=5400,
                wd=[1.10, 1.08, 1.06, 1.04, 1.00, 0.92, 0.88],
                rates=[0.82, 0.58, 0.46, 0.92, 0.99],
                aov=298.0, rep_rate=0.38, rep_orders=1.60, rep_aov_factor=0.85,
                spend=60000.0),
    OrderedDict(code='CBEC',  name='跨境官网/APP',      group='跨境', target=3000,
                wd=[1.05, 1.03, 1.02, 1.00, 0.98, 0.94, 0.92],
                rates=[0.66, 0.48, 0.36, 0.89, 0.97],
                aov=512.0, rep_rate=0.28, rep_orders=1.30, rep_aov_factor=0.88,
                spend=160000.0),
]
CH = {c['code']: c for c in CHANNELS}
GROUPS = OrderedDict([('自有', ['OWN', 'STORE']), ('平台', ['TM', 'JD']), ('内容', ['DY']), ('跨境', ['CBEC'])])

# ============ 人群字段与分层（输入） ============
SEGMENTS = ['孕早期', '孕中期', '孕晚期', '产后0-6月', '产后7-12月', '产后13-24月', '产后25-36月']
# 孕产周期对5个级间转化率的修正系数（孕中期=基准1.0；产后高需求段>1，孕早/高月龄<1）
SEG_MULT = {
    '孕早期':     [0.90, 0.88, 0.92, 1.00, 1.00],
    '孕中期':     [1.00, 1.00, 1.00, 1.00, 1.00],
    '孕晚期':     [1.07, 1.06, 1.05, 1.00, 1.00],
    '产后0-6月':  [1.10, 1.08, 1.06, 1.02, 1.00],
    '产后7-12月': [1.03, 1.02, 1.02, 1.00, 1.00],
    '产后13-24月': [1.00, 0.99, 0.99, 1.00, 1.00],
    '产后25-36月': [0.97, 0.96, 0.97, 1.00, 1.00],
}
# 各渠道注册用户的孕产周期构成（合计=1.0）
SEG_SHARES = {
    'OWN':   [0.14, 0.23, 0.28, 0.19, 0.08, 0.05, 0.03],
    'TM':    [0.16, 0.24, 0.26, 0.18, 0.08, 0.05, 0.03],
    'JD':    [0.14, 0.23, 0.28, 0.19, 0.08, 0.05, 0.03],
    'DY':    [0.22, 0.25, 0.22, 0.15, 0.08, 0.05, 0.03],
    'STORE': [0.10, 0.20, 0.28, 0.25, 0.09, 0.05, 0.03],
    'CBEC':  [0.13, 0.22, 0.29, 0.20, 0.08, 0.05, 0.03],
}
# 人群属性分布（全盘口径，合计=1.0）
AGE_DIST = OrderedDict([('≤25岁', 0.20), ('26-30岁', 0.36), ('31-35岁', 0.30), ('36岁及以上', 0.14)])
POWER_DIST = OrderedDict([('基础', 0.32), ('中', 0.47), ('高', 0.21)])
BEHAVIOR_DIST = OrderedDict([('种草内容型', 0.30), ('搜索比价型', 0.34), ('价格敏感型', 0.22), ('私域复购型', 0.14)])

# 分周转化漂移：触达策略迭代+品类运营优化带来的相对改善（W1基准）
DRIFT = [
    [1.000, 1.012, 1.024, 1.036],  # S0->S1 资料完善 +1.2%/周
    [1.000, 1.010, 1.020, 1.030],  # S1->S2 加购 +1.0%/周
    [1.000, 1.008, 1.016, 1.024],  # S2->S3 下单 +0.8%/周
    [1.000, 1.004, 1.008, 1.012],  # S3->S4 支付 +0.4%/周
    [1.000, 1.000, 1.000, 1.000],  # S4->S5 发货 平
]

MARGIN = 0.32  # 首单毛利率（附件05参数）


def r2(x):
    return round(x + 1e-9, 2)


def pct1(x):
    return f'{x * 100:.1f}%'


def ratio(a, b):
    return a / b if b else 0.0


def fill_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)


def stack_table(ws, title, headers, rows, widths):
    """在同一工作表底部追加一个带小标题的表（用于一Sheet多表）。"""
    ws.append([])
    ws.append([title])
    ws.cell(row=ws.max_row, column=1).font = TITLE_FONT
    ws.merge_cells(start_row=ws.max_row, start_column=1, end_row=ws.max_row, end_column=len(headers))
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)


def kv_sheet(ws, title, rows):
    fill_sheet(ws, title, ['项目', '内容'], rows, [24, 126])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


def allocate_ints(raws, target):
    """把 raw 浮点序列按最大余数法取整为恰好 target 的整数序列（保持顺序对应）。"""
    s = sum(raws)
    scaled = [x * target / s for x in raws] if s else [0.0] * len(raws)
    fl = [int(x) for x in scaled]
    rem = target - sum(fl)
    order = sorted(range(len(scaled)), key=lambda i: scaled[i] - fl[i], reverse=True)
    for i in order[:rem]:
        fl[i] += 1
    assert sum(fl) == target and min(fl) >= 0
    return fl


def allocate(total, shares):
    """把 total 按 shares 比例分摊为整数（最大余数法），合计恰为 total。"""
    return allocate_ints([total * s for s in shares], total)


# ============ 1. 生成每日注册数（确定性公式+按渠道目标规模校准） ============
ALL_DAYS = [COHORT_START + timedelta(days=i)
            for i in range((IMM_END - COHORT_START).days + 1)]  # 2026-03-16 ~ 2026-04-14 共30天
COHORT_DAYS = [d for d in ALL_DAYS if d <= COHORT_END]
IMM_DAYS = [d for d in ALL_DAYS if d >= IMM_START]
assert len(COHORT_DAYS) == 23 and len(IMM_DAYS) == 7

DAILY = {}
for ci, ch in enumerate(CHANNELS):
    base_daily = ch['target'] / 23.7  # 23天×周末系数均值≈23.7 的日均基数
    raws = []
    for i, d in enumerate(COHORT_DAYS + IMM_DAYS):
        dow = d.weekday()  # 0=周一
        trend = 1 + 0.0015 * i
        wiggle = 1 + 0.035 * (((i * 7 + ci * 3) % 5) - 2) / 2.0  # 确定性±3.5%波动
        raws.append(base_daily * ch['wd'][dow] * trend * wiggle)
    vals = allocate_ints(raws[:23], ch['target'])
    imm_target = int(round(sum(raws[23:])))
    vals += allocate_ints(raws[23:], imm_target)
    DAILY[ch['code']] = dict(zip(COHORT_DAYS + IMM_DAYS, vals))

COHORT_REG_TOTAL = sum(sum(DAILY[c['code']][d] for d in COHORT_DAYS) for c in CHANNELS)
IMM_REG_TOTAL = sum(sum(DAILY[c['code']][d] for d in IMM_DAYS) for c in CHANNELS)
CH_REG = {c['code']: sum(DAILY[c['code']][d] for d in COHORT_DAYS) for c in CHANNELS}

# ============ 2. 漏斗底账：渠道×人群×周 -> 6级整数人数 ============
# CELL[(ch_code, seg_idx, w_idx)] = [S0..S5]
# 先把(渠道,周)整数注册按孕产周期份额最大余数分摊，再逐级套级间转化率
SEG_REG = {}
for wi, (wc, ws, we, note) in enumerate(WINDOWS):
    wdays = [d for d in COHORT_DAYS if ws <= d <= we]
    for ch in CHANNELS:
        reg_w = sum(DAILY[ch['code']][d] for d in wdays)
        vals = allocate_ints([reg_w * s for s in SEG_SHARES[ch['code']]], reg_w)
        for si, v in enumerate(vals):
            SEG_REG[(ch['code'], si, wi)] = v

# CELL[(ch_code, seg_idx, w_idx)] = [S0..S5]
CELL = {}
for wi, (wc, ws, we, note) in enumerate(WINDOWS):
    for ch in CHANNELS:
        for si, seg in enumerate(SEGMENTS):
            n0 = SEG_REG[(ch['code'], si, wi)]
            stages = [n0]
            cum = 1.0
            for k in range(5):
                r = min(ch['rates'][k] * SEG_MULT[seg][k] * DRIFT[k][wi], 0.98)
                cum *= r
                stages.append(min(int(round(n0 * cum)), stages[-1]))
            CELL[(ch['code'], si, wi)] = stages


def agg(keyfn):
    out = {}
    for (c, s, w), st in CELL.items():
        key = keyfn(c, s, w)
        if key not in out:
            out[key] = [0] * 6
        for i, v in enumerate(st):
            out[key][i] += v
    return out


BY_W = agg(lambda c, s, w: w)                 # {0..3: [S0..S5]}
BY_C = agg(lambda c, s, w: c)                 # {ch_code: [S0..S5]}
BY_S = agg(lambda c, s, w: s)                 # {seg_idx: [S0..S5]}
BY_CS = agg(lambda c, s, w: (c, s))           # {(ch,seg): [S0..S5]}
BY_SW = agg(lambda c, s, w: (s, w))           # {(seg,w): [S0..S5]}
BY_CW = agg(lambda c, s, w: (c, w))           # {(ch,w): [S0..S5]}
STAGES = [sum(v[i] for v in CELL.values()) for i in range(6)]

# ============ 3. 汇总指标 ============
def ratio(a, b):
    return a / b if b else 0.0


DROPS = [STAGES[k - 1] - STAGES[k] for k in range(1, 6)]          # 5个级间流失
TOTAL_DROP = STAGES[0] - STAGES[5]
OVERALL_PAY = ratio(STAGES[4], STAGES[0])
OVERALL_SHIP = ratio(STAGES[5], STAGES[0])
OVERALL_ACT = ratio(STAGES[1], STAGES[0])

# 环节归因：每级间流失按原因份额分摊（最大余数法，合计=流失数）
REASONS = {
    1: [('未完成人工/短信触达确认', 0.34), ('触达疲劳抑制或频次上限拦截', 0.22),
        ('宝宝信息填写意愿低/暂不需要', 0.26), ('渠道来源缺激活引导（内容/跨境占比高）', 0.12),
        ('验证码/系统技术流失', 0.06)],
    2: [('浏览后未产生加购意向', 0.38), ('价格预期不符/等待大促', 0.24),
        ('品类-人群阶段不匹配', 0.18), ('优惠信息未感知', 0.12), ('加购链路技术流失', 0.08)],
    3: [('观望比价/等待活动', 0.30), ('优惠券门槛未达/预算不足', 0.26),
        ('结算流程繁琐流失', 0.14), ('库存/规格顾虑', 0.12), ('临时中断未完成', 0.18)],
    4: [('支付超时未完成（30分钟订单）', 0.45), ('支付渠道失败/风控拦截', 0.30),
        ('改地址/改规格后放弃', 0.15), ('重复下单取消', 0.10)],
    5: [('缺货/预售延期', 0.55), ('地址信息异常', 0.30), ('风控审核冻结', 0.15)],
}
ATTR = {k: allocate(DROPS[k - 1], [s for _, s in REASONS[k]]) for k in range(1, 6)}
ATTR_ROWS = {k: [(name, cnt, ratio(cnt, DROPS[k - 1])) for (name, _), cnt in zip(REASONS[k], ATTR[k])]
             for k in range(1, 6)}

# 渠道最大流失环节
CH_MAXLOSS = {}
for c in CHANNELS:
    st = BY_C[c['code']]
    drops = [st[k - 1] - st[k] for k in range(1, 6)]
    mi = max(range(5), key=lambda i: drops[i])
    CH_MAXLOSS[c['code']] = (mi + 1, drops[mi], ratio(drops[mi], st[0] - st[5]))

# ============ 4. 触达规则监控底账 ============
# 波次目标池（队列成熟口径）：WAV1=全部注册；WAV2=S0-S1未完善池；WAV3=S1-S3已激活未下单池；WAV4=S0-S4未首单支付池
WAVE_DEFS = [
    ('WAV-01', 'T+0 注册欢迎触达', '注册成功即推：新人礼包+首单券', lambda st: st[0]),
    ('WAV-02', 'T+1 资料完善提醒', '次日10:00-12:00，仅对未完善者', lambda st: st[0] - st[1]),
    ('WAV-03', 'T+3 加购召回与券提醒', '已激活未下单池，券+导购', lambda st: st[1] - st[3]),
    ('WAV-04', 'T+5~T+7 首单召回末波', '未首单支付池末波召回，未转化移交沉睡池', lambda st: st[0] - st[4]),
]
TOUCH_PARAMS = {
    'fatigue': [0.02, 0.03, 0.05, 0.08],   # 各波次疲劳抑制名单命中率
    'freq':    [0.01, 0.02, 0.04, 0.07],   # 7日频次上限拦截率
    'cover':   [0.97, 0.90, 0.62, 0.45],   # 合格池实际发送覆盖率
    'deliver': 0.965,                       # 送达率
}
OPEN_RATE = {  # 打开率[group][wave]
    '自有': [0.45, 0.38, 0.30, 0.25], '平台': [0.38, 0.32, 0.26, 0.21],
    '内容': [0.20, 0.16, 0.12, 0.10], '跨境': [0.34, 0.28, 0.22, 0.18],
}
CTR = {
    '自有': [0.16, 0.14, 0.11, 0.09], '平台': [0.12, 0.10, 0.08, 0.07],
    '内容': [0.10, 0.08, 0.06, 0.05], '跨境': [0.14, 0.12, 0.10, 0.08],
}
FATIGUE_LIST = int(round(STAGES[0] * 0.030))  # 近30天营销触达>=10次且0转化的疲劳抑制名单

TOUCH_WAVES = []   # (wave_code, wave_name, desc, group, pool, supp, blk, sent, deliv, opened, clicked)
for wi, (wcode, wname, wdesc, pool_fn) in enumerate(WAVE_DEFS):
    for g, codes in GROUPS.items():
        pool = sum(pool_fn(BY_C[c]) for c in codes)
        supp = int(round(pool * TOUCH_PARAMS['fatigue'][wi]))
        blk = int(round(pool * TOUCH_PARAMS['freq'][wi]))
        elig = pool - supp - blk
        sent = int(round(elig * TOUCH_PARAMS['cover'][wi]))
        deliv = int(round(sent * TOUCH_PARAMS['deliver']))
        opened = int(round(deliv * OPEN_RATE[g][wi]))
        clicked = int(round(opened * CTR[g][wi]))
        TOUCH_WAVES.append((wcode, wname, wdesc, g, pool, supp, blk, sent, deliv, opened, clicked))

TOUCH_WAVE_TOTALS = OrderedDict()
for w in TOUCH_WAVES:
    e = TOUCH_WAVE_TOTALS.setdefault(w[0], {'pool': 0, 'supp': 0, 'blk': 0, 'sent': 0, 'deliv': 0,
                                            'opened': 0, 'clicked': 0})
    for i, key in enumerate(['pool', 'supp', 'blk', 'sent', 'deliv', 'opened', 'clicked']):
        e[key] += w[4 + i]

# 人群触达覆盖指数：各孕产周期段人均触达强度相对全盘的比值
def seg_touches(si):
    st = BY_S[si]
    touches = 0
    for wi, (wcode, wname, wdesc, pool_fn) in enumerate(WAVE_DEFS):
        pool = pool_fn(st)
        elig = pool - int(round(pool * TOUCH_PARAMS['fatigue'][wi])) - int(round(pool * TOUCH_PARAMS['freq'][wi]))
        touches += int(round(elig * TOUCH_PARAMS['cover'][wi]))
    return touches


SEG_TOUCH = {si: seg_touches(si) for si in range(len(SEGMENTS))}
SEG_INTENSITY = {si: SEG_TOUCH[si] / BY_S[si][0] if BY_S[si][0] else 0.0 for si in range(len(SEGMENTS))}
OVERALL_INTENSITY = (sum(BY_S[si][0] * SEG_INTENSITY[si] for si in range(len(SEGMENTS))) / STAGES[0]
                     if STAGES[0] else 0.0)

# ============ 5. CAC 与 LTV 回收链 ============
ECON = []
for c in CHANNELS:
    code = c['code']
    st = BY_C[code]
    paid = st[4]
    cpa = c['spend'] / st[0]
    cac = c['spend'] / paid if paid else 0.0
    first_margin = c['aov'] * MARGIN
    first_payback = cac / first_margin if first_margin else 0.0
    rep_aov = c['aov'] * c['rep_aov_factor']
    ltv90 = first_margin + c['rep_orders'] * rep_aov * MARGIN
    monthly = ltv90 / 3.0
    ltv_payback = cac / monthly if monthly else 0.0
    ec = OrderedDict(code=code, name=c['name'], regs=st[0], paid=paid, spend=c['spend'],
                     cpa=cpa, cac=cac, aov=c['aov'], first_margin=first_margin,
                     first_payback=first_payback, rep_aov=rep_aov, ltv90=ltv90,
                     monthly=monthly, ltv_payback=ltv_payback,
                     rep_rate=c['rep_rate'], rep_orders=c['rep_orders'], rep_aov_factor=c['rep_aov_factor'])
    ec['verdict_first'] = ('优' if ec['first_payback'] <= 1 else '良' if ec['first_payback'] <= 2
                           else '关注' if ec['first_payback'] <= 4 else '警示')
    ec['verdict_ltv'] = ('优' if ec['ltv_payback'] <= 3 else '良' if ec['ltv_payback'] <= 6
                         else '关注' if ec['ltv_payback'] <= 12 else '警示')
    ECON.append(ec)
EC_BY_CODE = {e['code']: e for e in ECON}
for i, e in enumerate(sorted(ECON, key=lambda x: x['cac'])):
    e['cac_rank'] = i + 1
TOTAL_SPEND = sum(e['spend'] for e in ECON)
TOTAL_PAID = STAGES[4]
BLEND_CAC = TOTAL_SPEND / TOTAL_PAID
BLEND_LTV_PAYBACK = TOTAL_SPEND / sum(e['paid'] * e['ltv90'] / 3.0 for e in ECON)
BLEND_CPA = TOTAL_SPEND / STAGES[0]

# ============ 6. 断言：结构勾稽 ============
assert COHORT_REG_TOTAL == sum(ch['target'] for ch in CHANNELS) == 60000
assert STAGES[0] == 60000
for i in range(5):
    assert STAGES[i] > STAGES[i + 1], f'stage {i} not decreasing: {STAGES}'
# 三维聚合一致性：任意切面的6级人数加总必须等于STAGES
for tbl in (BY_W, BY_C, BY_S, BY_CS, BY_SW, BY_CW):
    for i in range(6):
        assert sum(v[i] for v in tbl.values()) == STAGES[i], f'agg mismatch {tbl}'
assert sum(DROPS) == TOTAL_DROP == STAGES[0] - STAGES[5]
for k in range(1, 6):
    assert sum(ATTR[k]) == DROPS[k - 1]
assert all(e['cac'] > 0 and e['ltv90'] > 0 for e in ECON)
# 每个(渠道,人群,周)单元格构造时已做级间单调钳制
for key, st in CELL.items():
    assert all(st[i] >= st[i + 1] for i in range(5)), f'cell not monotone {key}: {st}'

# ============ 附件01 漏斗口径与人群字段定义 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '漏斗分级定义'
rows = [(f'S{i}', STAGE_NAMES[i], STAGE_DEFS[i], STAGE_WINDOWS[i], STAGE_DENO,
         '同一用户按设备指纹+手机号+会员ID三通道去重；注销/封禁号不计入；'
         '跨渠道重复注册按末次归因渠道计1次；未成熟队列不进入分母') for i in range(6)]
fill_sheet(ws, f'{BRAND} · 新客激活漏斗分级定义（注册→首单，报告日{REPORT_DATE.isoformat()}）',
           ['级别', '环节', '完成口径', '观测窗口', '分子/分母', '排除与去重规则'], rows,
           [8, 16, 56, 24, 38, 62])
ws = wb.create_sheet('统计口径')
kv_sheet(ws, '队列窗、成熟规则与数据口径', [
    ('报告日', f'{REPORT_DATE.isoformat()}（2026-04-14）；日报覆盖成熟队列+当期预警'),
    ('成熟队列窗', f'{COHORT_START.isoformat()}~{COHORT_END.isoformat()}，共23天；全部队列在报告日前获得>=T+7观察期'),
    ('未成熟新增', f'{IMM_START.isoformat()}~{IMM_END.isoformat()}共7天新增注册仅作趋势参考，不并入成熟漏斗分母'),
    ('分周子队列', 'W1=03-16~03-22、W2=03-23~03-29、W3=03-30~04-05（均7天完整周）；W4=04-06~04-07仅2天不完整周，仅作环比参考'),
    ('转化观测窗', 'S1=T+1内、S2=T+3内、S3=T+5内、S4=下单后72h内（<=T+7）、S5=支付后48h内发货（<=T+7）'),
    ('级间转化率', 'S_k完成人数 / S_(k-1)完成人数；整体转化率=任一级 / S0注册成功'),
    ('环节归因', '各级间流失=上一级-本级；流失原因按附件03份额分摊，最大余数法取整，合计=流失数'),
    ('渠道归因', '末次点击归因：用户注册前最后一次有效触点渠道；跨渠道用户只计1个渠道'),
    ('数据源', '用户行为日志+订单中心+触达平台+渠道投放后台；T+1凌晨3点完成队列快照'),
    ('质量规则', '测试账号/内部员工/异常批量注册剔除；单渠道单日注册环比波动>±15%触发数据复核'),
])
ws = wb.create_sheet('人群字段定义')
fill_sheet(ws, '新客人群可执行字段定义（注册即采集，缺失走默认分层）',
           ['字段', '取值规则', '用途', '缺失处理'],
           [('孕产周期', '注册表单必填：孕早期(0-12周)/孕中期(13-27周)/孕晚期(28-40周)/产后0-6月/产后7-12月/产后13-24月/产后25-36月；以预产期或宝宝出生日期推算',
             '人群分层漏斗主切面；触达内容分层', '未填→默认孕中期基准层并触发T+1补全提醒'),
            ('年龄段', '妈妈年龄：≤25岁/26-30岁/31-35岁/36岁及以上', '画像分布与内容适配', '未填→按渠道默认分布补齐统计'),
            ('消费力档', '近90天全平台母婴实付：基础(<¥1,500)/中(¥1,500-3,999)/高(≥¥4,000)；新客无历史时按注册问卷自评+渠道标签推断',
             '券面额与货盘分层；LTV分层参照', '无历史→问卷自评优先，缺失归入中档'),
            ('渠道来源', '末次点击归因渠道：官方商城/天猫/京东/抖音/门店私域/跨境站', '渠道分层漏斗与CAC归因', '无点击记录→按落地页渠道归属'),
            ('行为特征标签', '近30天行为打标：种草内容型(内容曝光≥5次)/搜索比价型(搜索≥3次)/价格敏感型(券点击≥2次)/私域复购型(私域触达响应)',
             '触达内容与频次分层', '无行为→按渠道默认标签'),
            ('激活状态', 'S1完成标记：宝宝信息+兴趣标签齐备', '漏斗分母与触达池划分', 'T+7未完善→移交沉睡池')],
           [14, 80, 40, 52])
ws = wb.create_sheet('分周与预警阈值')
fill_sheet(ws, '分周子队列与日报预警阈值（输入参数）',
           ['项目', '取值', '说明'],
           [('W1', '2026-03-16~03-22', '完整周'),
            ('W2', '2026-03-23~03-29', '完整周'),
            ('W3', '2026-03-30~04-05', '完整周'),
            ('W4', '2026-04-06~04-07', '仅2天不完整周，环比仅作参考'),
            ('阈值-整体首单支付转化率', '队列<10%预警；W4环比W3下降>1.5pp关注', '日报红线'),
            ('阈值-级间转化率', '单级环比下降>3pp关注；连续2周下降>5pp预警', '定位环节'),
            ('阈值-LTV回收期', '渠道LTV90回收>6月关注、>12月预警；首单回收>4月警示', 'CAC质量'),
            ('阈值-触达疲劳', '疲劳抑制名单占注册>5%关注；单波疲劳抑制率>10%预警', '体验红线'),
            ('阈值-打开率', '内容渠道组打开率<15%建议切短信/私信；自有<30%检查推送通道', '触达质量'),
            ('阈值-数据质量', '渠道日注册环比>±15%或设备重复率>8%触发复核', '口径守门')],
           [30, 60, 70])
save(wb, ATT, '附件01_漏斗口径与人群字段定义.xlsx')

# ============ 附件02 注册队列与转化底账 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '每日注册明细'
rows = []
for d in ALL_DAYS:
    vals = [DAILY[c['code']][d] for c in CHANNELS]
    rows.append((d.isoformat(), '成熟队列' if d <= COHORT_END else '未成熟新增', *vals, sum(vals)))
fill_sheet(ws, f'{BRAND} · 每日注册数明细（2026-03-16~04-14，单位：人）',
           ['日期', '队列属性'] + [c['name'] for c in CHANNELS] + ['合计'],
           rows, [12, 12] + [13] * 6 + [10])
ws = wb.create_sheet('渠道×人群注册矩阵')
rows = []
for c in CHANNELS:
    for si, seg in enumerate(SEGMENTS):
        rows.append((c['name'], seg, BY_CS[(c['code'], si)][0]))
for si, seg in enumerate(SEGMENTS):
    rows.append(('小计-人群', seg, sum(BY_CS[(c['code'], si)][0] for c in CHANNELS)))
for c in CHANNELS:
    rows.append((c['name'], '小计-渠道', BY_C[c['code']][0]))
rows.append(('合计', '-', STAGES[0]))
fill_sheet(ws, '渠道×孕产周期注册人数矩阵（23天成熟队列）',
           ['渠道', '孕产周期', '注册人数'], rows, [22, 16, 12])
ws = wb.create_sheet('分周注册汇总')
rows = []
for wi, (wc, ws_, we, note) in enumerate(WINDOWS):
    for c in CHANNELS:
        rows.append((wc, note, c['name'], sum(DAILY[c['code']][d] for d in COHORT_DAYS if ws_ <= d <= we)))
for c in CHANNELS:
    rows.append(('未成熟', '2026-04-08~04-14（7天）', c['name'], sum(DAILY[c['code']][d] for d in IMM_DAYS)))
fill_sheet(ws, '分周与未成熟期注册汇总', ['子队列', '区间', '渠道', '注册人数'], rows,
           [10, 30, 22, 12])
ws = wb.create_sheet('漏斗底账-按渠道')
rows = []
for c in CHANNELS:
    st = BY_C[c['code']]
    rows.append((c['name'], *st, pct1(ratio(st[4], st[0])), pct1(ratio(st[5], st[0]))))
rows.append(('合计', *STAGES, pct1(OVERALL_PAY), pct1(OVERALL_SHIP)))
fill_sheet(ws, '渠道维度6级漏斗底账（23天成熟队列）',
           ['渠道'] + STAGE_NAMES + ['首单支付转化率', '首单履约转化率'], rows,
           [20] + [11] * 6 + [14, 14])
ws = wb.create_sheet('漏斗底账-按人群')
rows = []
for si, seg in enumerate(SEGMENTS):
    st = BY_S[si]
    rows.append((seg, *st, pct1(ratio(st[4], st[0])), pct1(ratio(st[5], st[0]))))
rows.append(('合计', *STAGES, pct1(OVERALL_PAY), pct1(OVERALL_SHIP)))
fill_sheet(ws, '孕产周期维度6级漏斗底账', ['孕产周期'] + STAGE_NAMES + ['首单支付转化率', '首单履约转化率'],
           rows, [14] + [11] * 6 + [14, 14])
ws = wb.create_sheet('漏斗底账-按周')
rows = []
for wi, (wc, ws_, we, note) in enumerate(WINDOWS):
    st = BY_W[wi]
    rows.append((wc, note.split('（')[0], *st, pct1(ratio(st[4], st[0])), pct1(ratio(st[5], st[0]))))
fill_sheet(ws, '分周6级漏斗底账（W4仅2天不完整周）',
           ['子队列', '周次'] + STAGE_NAMES + ['首单支付转化率', '首单履约转化率'],
           rows, [8, 8] + [11] * 6 + [14, 14])
ws = wb.create_sheet('人群属性分布')
rows = []
for name, dist in [('年龄段', AGE_DIST), ('消费力档', POWER_DIST), ('行为特征标签', BEHAVIOR_DIST)]:
    for k, share in dist.items():
        rows.append((name, k, share, int(round(STAGES[0] * share))))
rows.append(('合计校验', '-', 1.0, STAGES[0]))
fill_sheet(ws, '新客人群属性分布（全盘口径，基数=注册成功' + f'{STAGES[0]:,}' + '人）',
           ['字段', '取值', '占比', '人数'], rows, [16, 18, 10, 12])
save(wb, ATT, '附件02_注册队列与转化底账.xlsx')

# ============ 附件03 环节流失归因底账 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '归因原因字典'
rows = []
for k in range(1, 6):
    for (name, share), cnt in zip(REASONS[k], ATTR[k]):
        rows.append((k, f'S{k-1}→S{k}', name, share, cnt))
fill_sheet(ws, '环节流失归因原因字典（份额为全盘归因口径；分摊后人数合计=该级流失数）',
           ['级间', '环节', '流失原因', '份额', '分摊后流失人数'], rows, [8, 12, 52, 10, 16])
ws = wb.create_sheet('分环节流失总量')
rows = []
for k in range(1, 6):
    rows.append((k, f'S{k-1}→S{k}', STAGES[k-1], STAGES[k], DROPS[k-1],
                 ratio(DROPS[k-1], TOTAL_DROP), ratio(DROPS[k-1], STAGES[k-1])))
rows.append(('合计', 'S0→S5', STAGES[0], STAGES[5], TOTAL_DROP, 1.0, ratio(TOTAL_DROP, STAGES[0])))
fill_sheet(ws, '分环节流失总量与贡献占比（23天成熟队列）',
           ['级间', '环节', '上级人数', '本级人数', '流失人数', '占总流失比', '级间流失率'],
           rows, [8, 12, 12, 12, 12, 12, 12])
ws = wb.create_sheet('渠道最大流失环节')
rows = []
for c in CHANNELS:
    mi, drop, shr = CH_MAXLOSS[c['code']]
    st = BY_C[c['code']]
    hint = '加购环节为主攻' if mi == 1 else '下单环节为主攻' if mi == 2 else '激活/其他环节'
    rows.append((c['name'], f'S{mi}→S{mi+1}', STAGE_NAMES[mi] + '→' + STAGE_NAMES[mi+1], drop,
                 ratio(drop, st[0] - st[5]), st[mi], st[mi - 1] if mi else 0, hint))
fill_sheet(ws, '渠道维度最大流失环节定位（用于分层治理）',
           ['渠道', '级间', '环节', '流失人数', '占本渠道总流失比', '本级人数', '上级人数', '治理提示'],
           rows, [20, 10, 30, 12, 16, 12, 12, 22])
ws = wb.create_sheet('归因口径说明')
kv_sheet(ws, '环节归因口径与使用边界', [
    ('归因对象', '23天成熟队列（2026-03-16~04-07）各级间流失人数；未成熟新增不参与归因'),
    ('原因份额', '附件03份额为全盘口径估计值，由客服标签+行为日志+调研样本校准；渠道/人群差异在分层表中体现'),
    ('分摊方法', '流失数×份额后按最大余数法取整，各原因合计=该级流失数，不允许人工调数'),
    ('环节贡献', '占总流失比=该级流失÷(S0-S5)；用于识别最大漏点（本期S1→S2加购环节）'),
    ('边界', '归因描述相关性而非因果；单一用户可命中多原因，份额按主因归类'),
    ('更新频率', '日报T+1产出；周度复盘校准份额；份额漂移>5pp触发归因模型复审'),
])
save(wb, ATT, '附件03_环节流失归因底账.xlsx')

# ============ 附件04 触达规则与波次执行底账 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '触达规则'
fill_sheet(ws, f'{BRAND} · 新客激活触达规则（监控对象）',
           ['规则', '内容', '参数/阈值'],
           [('R1 时序波次', 'T+0注册欢迎触达→T+1资料完善提醒→T+3加购召回与券→T+5~T+7首单召回末波；未转化移交沉睡池',
             '4波次；波次间隔>=48h'),
            ('R2 疲劳度', '近30天营销触达≥10次且0转化→进入疲劳抑制名单，暂停营销触达7天；服务类消息（订单/物流）不受限',
             '抑制名单规模阈值=注册数5%'),
            ('R3 频次上限', '同一用户7日滚动窗口营销触达≤4次；高意向段（孕晚+产后0-6月）≤5次；超限请求自动拦截',
             '拦截率>10%触发波次复盘'),
            ('R4 分群分层', '孕早期=孕产知识+待产清单；孕中期=胎教/辅食储备；孕晚期=待产包/口粮；产后0-6月=月子/喂养；产后7月+=辅食/玩具/出行',
             '内容与货盘按孕产周期分层'),
            ('R5 渠道约束', '抖音渠道Push权限率低→短信权重上调；跨境站按用户所在时区当地9:00-12:00触达；门店私域企微+短信双轨',
             '时区违规触达=0'),
            ('R6 退出机制', 'T+7未首单支付→退出激活波次，进入沉睡池；沉睡池90天未唤醒转低频维护',
             '退出率纳入周报')],
           [16, 92, 52])
ws = wb.create_sheet('波次执行底账')
rows = [(w[0], w[1], w[2], w[3], w[4], w[5], w[6], w[7], w[8], w[9], w[10]) for w in TOUCH_WAVES]
fill_sheet(ws, '4波次×4渠道组触达执行底账（池规模=漏斗缺口估算口径）',
           ['波次', '波次名', '策略', '渠道组', '目标池', '疲劳抑制', '频次拦截', '实际发送', '送达', '打开', '点击'],
           rows, [9, 20, 40, 8, 11, 10, 10, 10, 10, 10, 10])
ws = wb.create_sheet('疲劳与频次监控')
tot_pool = sum(TOUCH_WAVE_TOTALS[w]['pool'] for w in TOUCH_WAVE_TOTALS)
tot_supp = sum(TOUCH_WAVE_TOTALS[w]['supp'] for w in TOUCH_WAVE_TOTALS)
tot_blk = sum(TOUCH_WAVE_TOTALS[w]['blk'] for w in TOUCH_WAVE_TOTALS)
tot_sent = sum(TOUCH_WAVE_TOTALS[w]['sent'] for w in TOUCH_WAVE_TOTALS)
tot_deliv = sum(TOUCH_WAVE_TOTALS[w]['deliv'] for w in TOUCH_WAVE_TOTALS)
tot_opened = sum(TOUCH_WAVE_TOTALS[w]['opened'] for w in TOUCH_WAVE_TOTALS)
max_blk_rate = max(w[6] / w[4] for w in TOUCH_WAVES if w[4])
rows = [
    ('疲劳抑制名单规模', FATIGUE_LIST, f'占注册{ratio(FATIGUE_LIST, STAGES[0]):.1%}；阈值5%',
     '关注' if ratio(FATIGUE_LIST, STAGES[0]) > 0.05 else '正常'),
    ('全波次疲劳抑制合计', tot_supp, f'占目标池总触达{ratio(tot_supp, tot_pool):.1%}', '分波次看：WAV-04抑制率最高'),
    ('全波次频次拦截合计', tot_blk, f'占目标池{ratio(tot_blk, tot_pool):.1%}；阈值单波>10%',
     '预警' if max_blk_rate > 0.10 else '正常'),
    ('全波次发送合计', tot_sent, f'实际发送/目标池={ratio(tot_sent, tot_pool):.1%}', '覆盖受疲劳与频次规则约束'),
    ('全波次打开合计', tot_opened, f'打开/送达={ratio(tot_opened, tot_deliv):.1%}', '分渠道组看：内容组显著低于自有'),
]
fill_sheet(ws, '触达疲劳度与频次上限监控汇总', ['指标', '数值', '口径', '判定'], rows, [28, 14, 62, 40])
ws = wb.create_sheet('人群触达覆盖')
rows = []
for si, seg in enumerate(SEGMENTS):
    idx = SEG_INTENSITY[si] / OVERALL_INTENSITY * 100 if OVERALL_INTENSITY else 0
    rows.append((seg, BY_S[si][0], SEG_TOUCH[si], round(SEG_INTENSITY[si], 3), round(idx, 1)))
rows.append(('合计/全盘', STAGES[0], sum(SEG_TOUCH.values()), round(OVERALL_INTENSITY, 3), 100.0))
fill_sheet(ws, '分人群触达覆盖指数（人均触达强度/全盘均值×100）',
           ['孕产周期', '注册人数', '估算触达人次', '人均触达强度', '覆盖指数'], rows,
           [14, 12, 14, 14, 12])
save(wb, ATT, '附件04_触达规则与波次执行底账.xlsx')

# ============ 附件05 渠道成本与LTV参数 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '渠道成本参数'
rows = []
for e in sorted(ECON, key=lambda x: x['cac_rank']):
    rows.append((e['name'], e['regs'], e['paid'], e['spend'], r2(e['cpa']), r2(e['cac']), e['cac_rank']))
rows.append(('合计', STAGES[0], TOTAL_PAID, TOTAL_SPEND, r2(BLEND_CPA), r2(BLEND_CAC), '-'))
fill_sheet(ws, '渠道拉新成本参数与CAC测算（23天成熟队列）',
           ['渠道', '注册人数', '首单支付新客', '渠道拉新花费(元)', '注册成本CPA(元)', '首单CAC(元)', 'CAC排名'],
           rows, [20, 12, 14, 18, 16, 14, 10])
ws = wb.create_sheet('LTV模型参数')
fill_sheet(ws, 'LTV90与回收期模型参数（输入）',
           ['参数', '取值', '口径说明'],
           [('首单毛利率', MARGIN, '首单GMV×毛利率=首单毛利贡献（不含履约费前口径）'),
            ('LTV窗口', '首单后90天', 'T+90内全部订单毛利贡献'),
            ('复购率/复购单数/复购折扣', '分渠道见成本底账', 'rep_rate=90天复购用户占比；rep_orders=复购用户90天平均单数；rep_aov_factor=复购客单价/首单客单价'),
            ('LTV90公式', '首单AOV×毛利率 + 复购单数×(首单AOV×复购折扣)×毛利率', '每新客90天预测毛利贡献'),
            ('月均贡献', 'LTV90÷3', '90天≈3个月摊销'),
            ('LTV回收期', '首单CAC÷月均贡献', '单位：月'),
            ('首单回收期', '首单CAC÷(首单AOV×毛利率)', '仅靠首单毛利回收CAC的月数'),
            ('判定阈值', '首单回收:≤1优/>1-2良/>2-4关注/>4警示；LTV回收:≤3优/>3-6良/>6-12关注/>12警示', '双指标交叉判定')],
           [24, 56, 90])
ws = wb.create_sheet('LTV测算底账')
rows = []
for e in sorted(ECON, key=lambda x: x['cac_rank']):
    rows.append((e['name'], e['aov'], e['rep_rate'], e['rep_orders'], e['rep_aov_factor'], e['rep_aov'],
                 r2(e['first_margin']), r2(e['ltv90']), r2(e['monthly']), r2(e['cac']),
                 r2(e['first_payback']), e['verdict_first'], r2(e['ltv_payback']), e['verdict_ltv']))
rows.append(('合计/加权', '-', '-', '-', '-', '-', '-', '-', '-', r2(BLEND_CAC), '-', '-', r2(BLEND_LTV_PAYBACK), '-'))
fill_sheet(ws, '分渠道LTV90与回收期测算底账',
           ['渠道', '首单AOV', '90天复购率', '复购单数', '复购折扣', '复购AOV', '首单毛利', 'LTV90', '月均贡献',
            '首单CAC', '首单回收期(月)', '首单判定', 'LTV回收期(月)', 'LTV判定'],
           rows, [18, 10, 11, 10, 10, 10, 11, 10, 11, 11, 14, 10, 14, 10])
ws = wb.create_sheet('测算口径说明')
kv_sheet(ws, 'CAC与LTV口径边界', [
    ('CAC口径', '首单CAC=渠道拉新花费÷首单支付成功新客数；注册成本CPA=花费÷注册成功数；两口径并列表述'),
    ('花费范围', '窗口期内该渠道全部拉新投放（信息流/搜索/达人/私域活动），不含存量召回与品牌广告'),
    ('LTV口径', '预测值非实测：基于首单AOV、毛利率与历史复购参数；跨境渠道复购折扣按保税复购周期调整'),
    ('回收期', '首单回收期衡量现金流安全边际；LTV回收期衡量90天投资回报；二者取严者作为渠道评级输入'),
    ('使用边界', 'LTV为预测口径，用于预算分配与渠道评级，不作为财务确认收入；大促期数据不适用本模型'),
])
save(wb, ATT, '附件05_渠道成本与LTV参数.xlsx')

# ============ 交付物：新客激活漏斗监控日报 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '日报总览'
kv_sheet(ws, f'{BRAND} · 新客激活漏斗监控日报（{REPORT_DATE.isoformat()}）', [
    ('报告口径', f'成熟队列={COHORT_START.isoformat()}~{COHORT_END.isoformat()}共23天（全部T+7成熟）；'
               f'未成熟新增={IMM_START.isoformat()}~{IMM_END.isoformat()}共7天仅注册数参考'),
    ('核心KPI', f'注册成功{STAGES[0]:,}人；资料完善{STAGES[1]:,}（{pct1(ratio(STAGES[1],STAGES[0]))}）；'
               f'加购/收藏{STAGES[2]:,}（{pct1(ratio(STAGES[2],STAGES[0]))}）；首单提交{STAGES[3]:,}；'
               f'首单支付{STAGES[4]:,}（整体{pct1(OVERALL_PAY)}）；首单发货{STAGES[5]:,}（履约{pct1(OVERALL_SHIP)}）'),
    ('最大漏点', f'S1→S2加购环节流失{DROPS[1]:,}人，占总流失{ratio(DROPS[1],TOTAL_DROP):.1%}；'
               f'S0→S1激活环节流失{DROPS[0]:,}人占{ratio(DROPS[0],TOTAL_DROP):.1%}；S2→S3下单环节流失{DROPS[2]:,}人占{ratio(DROPS[2],TOTAL_DROP):.1%}'),
    ('分周走势', f'首单支付转化率W1={pct1(ratio(BY_W[0][4],BY_W[0][0]))}→W2={pct1(ratio(BY_W[1][4],BY_W[1][0]))}→'
               f'W3={pct1(ratio(BY_W[2][4],BY_W[2][0]))}→W4={pct1(ratio(BY_W[3][4],BY_W[3][0]))}'
               f'（W4仅2天不完整周）；注册日均{STAGES[0]/23:.0f}人，未成熟期日均{IMM_REG_TOTAL/7:.0f}人'),
    ('渠道分化', f'首单支付转化率：门店私域{pct1(ratio(BY_C["STORE"][4],BY_C["STORE"][0]))}最高、'
               f'抖音{pct1(ratio(BY_C["DY"][4],BY_C["DY"][0]))}最低；CAC：门店¥{EC_BY_CODE["STORE"]["cac"]:.0f}最低、'
               f'跨境¥{EC_BY_CODE["CBEC"]["cac"]:.0f}最高'),
    ('成本回收', f'全盘首单CAC=¥{BLEND_CAC:.0f}、LTV90回收期={BLEND_LTV_PAYBACK:.2f}月；'
               f'抖音LTV回收{EC_BY_CODE["DY"]["ltv_payback"]:.1f}月进入关注区间'),
    ('触达健康', f'疲劳抑制名单{FATIGUE_LIST:,}人（占注册{ratio(FATIGUE_LIST,STAGES[0]):.1%}）；'
               f'内容渠道组WAV-04打开率{pct1(OPEN_RATE["内容"][3])}低于15%阈值，建议切短信/私信'),
    ('预警条数', '详见「预警与行动项」：2条预警+3条关注+2条提示，无数据质量红线'),
])
ws = wb.create_sheet('逐级漏斗')
rows = []
for i in range(6):
    rows.append((STAGE_NAMES[i], STAGE_WINDOWS[i], STAGES[i],
                 pct1(ratio(STAGES[i], STAGES[i - 1])) if i else '-',
                 pct1(ratio(STAGES[i], STAGES[0])),
                 STAGES[i] - STAGES[i + 1] if i < 5 else '-'))
fill_sheet(ws, '注册→首单6级漏斗（23天成熟队列，人数/转化率）',
           ['环节', '观测窗', '完成人数', '级间转化率', '整体转化率(vs S0)', '下级流失人数'], rows,
           [14, 26, 12, 12, 18, 14])
rows = []
for wi, (wc, ws_, we, note) in enumerate(WINDOWS):
    st = BY_W[wi]
    rows.append((wc, note, st[0], st[1], st[2], st[3], st[4], st[5],
                 pct1(ratio(st[4], st[0])), pct1(ratio(st[1], st[0])), pct1(ratio(st[4], st[3]))))
stack_table(ws, '分周漏斗对比（W4仅2天不完整周，环比仅作趋势参考）',
            ['子队列', '周次', 'S0注册', 'S1完善', 'S2加购', 'S3下单', 'S4支付', 'S5发货',
             '首单支付转化率', '激活率S0→S1', '下单→支付率'], rows,
            [8, 18, 10, 10, 10, 10, 10, 10, 14, 12, 14])
ws = wb.create_sheet('环节归因')
rows = []
for k in range(1, 6):
    rows.append((f'—— S{k-1}→S{k} {STAGE_NAMES[k-1]}→{STAGE_NAMES[k]} ——', '', '', ''))
    rows.append(('流失人数', DROPS[k - 1], f'占总流失{ratio(DROPS[k - 1], TOTAL_DROP):.1%}',
                 f'级间流失率{pct1(ratio(DROPS[k - 1], STAGES[k - 1]))}'))
    for name, cnt, shr in ATTR_ROWS[k]:
        rows.append((name, cnt, pct1(shr), ''))
fill_sheet(ws, '环节流失归因（各级流失按原因分摊，合计=流失数）',
           ['归因项', '人数', '占本级流失比', '备注'], rows, [56, 12, 18, 40])
ws = wb.create_sheet('渠道分层漏斗')
rows = []
for c in CHANNELS:
    st = BY_C[c['code']]
    mi, drop, shr = CH_MAXLOSS[c['code']]
    rows.append((c['name'], st[0], st[1], st[2], st[3], st[4], st[5],
                 pct1(ratio(st[1], st[0])), pct1(ratio(st[4], st[0])), pct1(ratio(st[5], st[0])),
                 f'S{mi}→S{mi+1}', drop))
rows.append(('合计', *STAGES, pct1(ratio(STAGES[1], STAGES[0])), pct1(OVERALL_PAY), pct1(OVERALL_SHIP), '-', '-'))
fill_sheet(ws, '渠道分层漏斗（23天成熟队列）',
           ['渠道', 'S0注册', 'S1完善', 'S2加购', 'S3下单', 'S4支付', 'S5发货',
            '激活率', '首单支付转化率', '履约转化率', '最大流失环节', '该环节流失人数'],
           rows, [20] + [10] * 6 + [12, 14, 12, 16, 16])
ws = wb.create_sheet('人群分层漏斗')
rows = []
for si, seg in enumerate(SEGMENTS):
    st = BY_S[si]
    rows.append((seg, st[0], st[1], st[2], st[3], st[4], st[5],
                 pct1(ratio(st[1], st[0])), pct1(ratio(st[4], st[0])), pct1(ratio(st[5], st[0]))))
rows.append(('合计', *STAGES, pct1(ratio(STAGES[1], STAGES[0])), pct1(OVERALL_PAY), pct1(OVERALL_SHIP)))
fill_sheet(ws, '孕产周期分层漏斗（可执行字段=孕产周期，见附件01字段定义）',
           ['孕产周期', 'S0注册', 'S1完善', 'S2加购', 'S3下单', 'S4支付', 'S5发货',
            '激活率', '首单支付转化率', '履约转化率'], rows,
           [14] + [10] * 6 + [10, 14, 14])
for title, dist in [('年龄段分布', AGE_DIST), ('消费力档分布', POWER_DIST), ('行为特征分布', BEHAVIOR_DIST)]:
    rows = [(k, v, int(round(STAGES[0] * v)), pct1(v)) for k, v in dist.items()]
    rows.append(('合计', 1.0, STAGES[0], '100.0%'))
    stack_table(ws, f'新客{title}（全盘口径）', ['取值', '占比', '人数', '占比%'], rows, [20, 10, 12, 10])
ws = wb.create_sheet('三维交叉')
rows = []
for c in CHANNELS:
    row = [c['name']]
    for si in range(len(SEGMENTS)):
        st = BY_CS[(c['code'], si)]
        row.append(pct1(ratio(st[4], st[0])) if st[0] else '-')
    row.append(pct1(ratio(BY_C[c['code']][4], BY_C[c['code']][0])))
    rows.append(tuple(row))
fill_sheet(ws, '三维交叉①：渠道×孕产周期 首单支付转化率矩阵（23天成熟队列）',
           ['渠道'] + SEGMENTS + ['渠道合计'], rows, [20] + [11] * 8)
rows = []
for c in CHANNELS:
    row = [c['name']]
    for wi in range(4):
        st = BY_CW[(c['code'], wi)]
        row.append(pct1(ratio(st[4], st[0])) if st[0] else '-')
    rows.append(tuple(row))
stack_table(ws, '三维交叉②：渠道×分周 首单支付转化率（W4仅2天不完整周）',
            ['渠道', 'W1(03-16~22)', 'W2(03-23~29)', 'W3(03-30~04-05)', 'W4(04-06~07,2天)'],
            rows, [20, 16, 16, 18, 20])
rows = []
for si, seg in enumerate(SEGMENTS):
    row = [seg]
    for wi in range(4):
        st = BY_SW[(si, wi)]
        row.append(pct1(ratio(st[4], st[0])) if st[0] else '-')
    rows.append(tuple(row))
stack_table(ws, '三维交叉③：孕产周期×分周 首单支付转化率',
            ['孕产周期', 'W1', 'W2', 'W3', 'W4(2天)'], rows, [16, 12, 12, 12, 14])
ws.append([])
ws.append(['口径说明', '三维交叉=渠道×孕产周期×分周注册队列的首单支付转化率切面；W4仅2天不完整周；'
                    '人群主切面为孕产周期（可执行字段见附件01），年龄段/消费力/行为标签为全盘分布切面；'
                    '交叉矩阵分母=该单元格注册成功人数，单元格<30人时仅作趋势参考'])
ws.append(['数据边界', '未成熟新增（04-08~04-14）不进入任何转化率分母；分周改善来自触达迭代与品类运营，非统计口径变化'])
ws = wb.create_sheet('触达规则监控')
rows = []
for w in TOUCH_WAVES:
    rows.append((w[0], w[1], w[3], w[4], w[5], w[6], w[7], w[8], w[9], w[10],
                 pct1(ratio(w[9], w[8])), pct1(ratio(w[6], w[4])) if w[4] else '-'))
fill_sheet(ws, '触达波次监控（4波次×4渠道组；池=漏斗缺口估算口径）',
           ['波次', '波次名', '渠道组', '目标池', '疲劳抑制', '频次拦截', '实际发送', '送达', '打开', '点击',
            '打开率', '频次拦截率'], rows,
           [9, 20, 8, 11, 10, 10, 10, 10, 10, 10, 10, 12])
rows = [
    ('疲劳抑制名单', FATIGUE_LIST, f'占注册{ratio(FATIGUE_LIST, STAGES[0]):.1%}（阈值5%）'),
    ('全波次疲劳抑制合计', TOUCH_WAVE_TOTALS['WAV-01']['supp'] + TOUCH_WAVE_TOTALS['WAV-02']['supp']
     + TOUCH_WAVE_TOTALS['WAV-03']['supp'] + TOUCH_WAVE_TOTALS['WAV-04']['supp'],
     '分波次：越靠后波次抑制越多，属规则预期'),
    ('全波次频次拦截合计', TOUCH_WAVE_TOTALS['WAV-01']['blk'] + TOUCH_WAVE_TOTALS['WAV-02']['blk']
     + TOUCH_WAVE_TOTALS['WAV-03']['blk'] + TOUCH_WAVE_TOTALS['WAV-04']['blk'],
     '7日≤4次/高意向段≤5次规则拦截'),
    ('内容渠道组打开率(WAV-04)', pct1(OPEN_RATE['内容'][3]), '低于15%阈值→建议切短信/私信'),
    ('跨境时区合规', '0违规', '当地9:00-12:00触达窗口执行率100%（系统日志抽查）'),
]
stack_table(ws, '触达健康指标', ['监控项', '数值', '口径/判定'], rows, [30, 18, 90])
ws = wb.create_sheet('CAC与LTV回收')
rows = []
for e in sorted(ECON, key=lambda x: x['cac_rank']):
    rows.append((e['name'], e['regs'], e['paid'], r2(e['spend']), r2(e['cpa']), r2(e['cac']),
                 e['cac_rank'], e['aov'], r2(e['ltv90']), r2(e['monthly']),
                 r2(e['first_payback']), e['verdict_first'], r2(e['ltv_payback']), e['verdict_ltv']))
rows.append(('全盘加权', STAGES[0], TOTAL_PAID, r2(TOTAL_SPEND), r2(BLEND_CPA), r2(BLEND_CAC), '-', '-', '-', '-', '-', '-', r2(BLEND_LTV_PAYBACK), '-'))
fill_sheet(ws, '渠道CAC与LTV90回收期（23天成熟队列；LTV为预测口径）',
           ['渠道', '注册', '首单支付', '拉新花费', 'CPA', '首单CAC', 'CAC排名', '首单AOV', 'LTV90', '月均贡献',
            '首单回收期(月)', '首单判定', 'LTV回收期(月)', 'LTV判定'],
           rows, [18, 10, 10, 12, 9, 10, 9, 9, 9, 10, 13, 9, 13, 9])
ws = wb.create_sheet('预警与行动项')
dy = EC_BY_CODE['DY']
cbec = EC_BY_CODE['CBEC']
drop_act_share = ratio(DROPS[0], TOTAL_DROP)
drop_add_share = ratio(DROPS[1], TOTAL_DROP)
rows = [
    ('P1-预警', f'抖音渠道LTV90回收期{dy["ltv_payback"]:.1f}月>6月关注线、首单回收{dy["first_payback"]:.1f}月>4月警示线',
     f'内容流量激活弱(S1转化{pct1(ratio(BY_C["DY"][1],BY_C["DY"][0]))}低于全盘)且CAC=¥{dy["cac"]:.0f}全盘第2高；'
     '行动：下线泛人群包，切换高意向人群包+短信触达，2周内复测；若LTV回收仍>6月则降权预算30%', '增长策略组'),
    ('P2-预警', f'内容渠道组WAV-04打开率{pct1(OPEN_RATE["内容"][3])}<15%阈值',
     '抖音Push权限率低导致末波触达失效；行动：WAV-04对内容组改短信+私信双轨，模板按孕产周期分层，T+3复测打开率', '用户触达组'),
    ('C1-关注', f'S1→S2加购环节流失{DROPS[1]:,}人占总流失{drop_add_share:.1%}，为最大漏点',
     '行动：加购券前置到T+1~T+3窗口（当前T+3才发券）；对价格敏感型人群测试满减门槛下调；目标2周内该级转化+3pp', '品类运营组'),
    ('C2-关注', f'S0→S1激活流失{DROPS[0]:,}人占总流失{drop_act_share:.1%}，疲劳抑制与频次拦截为主因之一',
     '行动：T+0欢迎触达内容前置宝宝月龄选择（一步激活）；疲劳名单用户改服务类消息承接；复核抑制名单7天解除效果', '用户触达组'),
    ('C3-关注', f'跨境渠道首单CAC=¥{cbec["cac"]:.0f}全盘最高，但LTV回收{cbec["ltv_payback"]:.1f}月处良区间',
     '行动：高客单支撑回收，维持投放但优化时区触达与复购召回；监控90天复购率是否达28%假设', '跨境业务组'),
    ('D1-提示', f'未成熟新增7天注册{IMM_REG_TOTAL:,}人，日均{IMM_REG_TOTAL/7:.0f}人高于成熟期日均{STAGES[0]/23:.0f}人',
     '行动：04-08~04-14注册在04-15起陆续T+7成熟，下期日报并入漏斗；关注是否为渠道投放加量所致', '数据组'),
    ('D2-提示', 'W4仅2天不完整周，首单支付转化率环比仅作趋势参考',
     '行动：下期以完整周口径复核W4环比结论', '数据组'),
]
fill_sheet(ws, '日报预警与行动项（阈值见附件01分周与预警阈值）',
           ['级别', '事项', '依据与行动', '责任组'], rows, [10, 56, 92, 14])
save(wb, DEL, '棉朵BloomBaby新客激活漏斗监控日报.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('brand', BRAND), ('report_date', REPORT_DATE.isoformat()),
    ('cohort_window', OrderedDict([('start', COHORT_START.isoformat()), ('end', COHORT_END.isoformat()),
                                    ('days', 23), ('mature_rule', '全部队列T+7观察期完成')])),
    ('immature_window', OrderedDict([('start', IMM_START.isoformat()), ('end', IMM_END.isoformat()),
                                      ('days', 7), ('regs', IMM_REG_TOTAL),
                                      ('daily_avg', round(IMM_REG_TOTAL / 7, 1))])),
    ('registrations', OrderedDict([
        ('cohort_total', STAGES[0]), ('target_total', 60000),
        ('by_channel', OrderedDict((c['code'], CH_REG[c['code']]) for c in CHANNELS)),
        ('daily_avg', round(STAGES[0] / 23, 1)),
    ])),
    ('funnel_stages', OrderedDict([
        ('counts', OrderedDict((STAGE_NAMES[i], STAGES[i]) for i in range(6))),
        ('step_rates_pct', OrderedDict((f'S{i-1}toS{i}', round(ratio(STAGES[i], STAGES[i - 1]) * 100, 2))
                                       for i in range(1, 6))),
        ('overall_pay_pct', round(OVERALL_PAY * 100, 2)),
        ('overall_ship_pct', round(OVERALL_SHIP * 100, 2)),
        ('overall_act_pct', round(OVERALL_ACT * 100, 2)),
        ('total_drop', TOTAL_DROP),
    ])),
    ('weekly_funnel', OrderedDict((WINDOWS[i][0], OrderedDict([
        ('days', (WINDOWS[i][2] - WINDOWS[i][1]).days + 1), ('regs', BY_W[i][0]),
        ('act_rate_pct', round(ratio(BY_W[i][1], BY_W[i][0]) * 100, 2)),
        ('pay_rate_pct', round(ratio(BY_W[i][4], BY_W[i][0]) * 100, 2)),
        ('ship_rate_pct', round(ratio(BY_W[i][5], BY_W[i][0]) * 100, 2)),
        ('pay_from_order_pct', round(ratio(BY_W[i][4], BY_W[i][3]) * 100, 2)),
    ])) for i in range(4))),
    ('channel_funnel', OrderedDict((c['code'], OrderedDict([
        ('regs', BY_C[c['code']][0]), ('paid', BY_C[c['code']][4]), ('shipped', BY_C[c['code']][5]),
        ('act_rate_pct', round(ratio(BY_C[c['code']][1], BY_C[c['code']][0]) * 100, 2)),
        ('pay_rate_pct', round(ratio(BY_C[c['code']][4], BY_C[c['code']][0]) * 100, 2)),
        ('ship_rate_pct', round(ratio(BY_C[c['code']][5], BY_C[c['code']][0]) * 100, 2)),
        ('max_loss_stage', f"S{CH_MAXLOSS[c['code']][0]}→S{CH_MAXLOSS[c['code']][0] + 1}"),
        ('max_loss_count', CH_MAXLOSS[c['code']][1]),
    ])) for c in CHANNELS)),
    ('segment_funnel', OrderedDict((SEGMENTS[i], OrderedDict([
        ('regs', BY_S[i][0]), ('paid', BY_S[i][4]), ('act_rate_pct', round(ratio(BY_S[i][1], BY_S[i][0]) * 100, 2)),
        ('pay_rate_pct', round(ratio(BY_S[i][4], BY_S[i][0]) * 100, 2)),
        ('ship_rate_pct', round(ratio(BY_S[i][5], BY_S[i][0]) * 100, 2)),
    ])) for i in range(len(SEGMENTS)))),
    ('attribution', OrderedDict((f'S{k-1}toS{k}', OrderedDict([
        ('drop', DROPS[k - 1]), ('share_of_total_drop_pct', round(ratio(DROPS[k - 1], TOTAL_DROP) * 100, 1)),
        ('reasons', OrderedDict((n, cnt) for (n, _), cnt in zip(REASONS[k], ATTR[k]))),
    ])) for k in range(1, 6))),
    ('touch_monitoring', OrderedDict([
        ('fatigue_list', FATIGUE_LIST), ('fatigue_list_pct', round(ratio(FATIGUE_LIST, STAGES[0]) * 100, 2)),
        ('wave_totals', OrderedDict((w[0], TOUCH_WAVE_TOTALS[w[0]]) for w in TOUCH_WAVES)),
        ('total_supp', sum(TOUCH_WAVE_TOTALS[w]['supp'] for w in TOUCH_WAVE_TOTALS)),
        ('total_blk', sum(TOUCH_WAVE_TOTALS[w]['blk'] for w in TOUCH_WAVE_TOTALS)),
        ('content_open_wav4_pct', round(OPEN_RATE['内容'][3] * 100, 1)),
        ('segment_coverage_index', OrderedDict((SEGMENTS[i], round(SEG_INTENSITY[i] / OVERALL_INTENSITY * 100, 1))
                                               for i in range(len(SEGMENTS)))),
    ])),
    ('economics', OrderedDict([
        ('total_spend', TOTAL_SPEND), ('blend_cpa', round(BLEND_CPA, 2)), ('blend_cac', round(BLEND_CAC, 2)),
        ('blend_ltv_payback_months', round(BLEND_LTV_PAYBACK, 2)),
        ('by_channel', OrderedDict((e['code'], OrderedDict([
            ('regs', e['regs']), ('paid', e['paid']), ('spend', e['spend']),
            ('cpa', round(e['cpa'], 2)), ('cac', round(e['cac'], 2)), ('cac_rank', e['cac_rank']),
            ('aov', e['aov']), ('ltv90', round(e['ltv90'], 2)), ('monthly_contrib', round(e['monthly'], 2)),
            ('first_payback_months', round(e['first_payback'], 2)), ('ltv_payback_months', round(e['ltv_payback'], 2)),
            ('verdict_first', e['verdict_first']), ('verdict_ltv', e['verdict_ltv']),
        ])) for e in sorted(ECON, key=lambda x: x['cac_rank']))),
    ])),
    ('alerts', [
        f'DY-LTV回收{dy["ltv_payback"]:.1f}月关注/首单回收{dy["first_payback"]:.1f}月警示',
        f'内容组WAV-04打开率{pct1(OPEN_RATE["内容"][3])}<15%',
        f'S1→S2加购环节为最大漏点(流失{DROPS[1]:,}占{ratio(DROPS[1], TOTAL_DROP):.1%})',
        f'S0→S1激活环节流失{DROPS[0]:,}占{ratio(DROPS[0], TOTAL_DROP):.1%}',
        f'CBEC-CAC¥{cbec["cac"]:.0f}最高但LTV回收{cbec["ltv_payback"]:.1f}月良区间',
        f'未成熟新增日均{IMM_REG_TOTAL / 7:.0f}高于成熟期日均{STAGES[0] / 23:.0f}',
    ]),
    ('identity', '60000=13200+15600+12000+10800+5400+3000; STAGES递减; '
                 'DROPS和=STAGES[0]-STAGES[5]; ATTR[k]和=DROPS[k-1]; '
                 'BY_W/BY_C/BY_S/BY_CS/BY_SW/BY_CW各级加总=STAGES; '
                 'CAC=spend/S4; LTV90=AOV*0.32+rep_orders*AOV*rep_factor*0.32; '
                 'LTV回收=CAC/(LTV90/3); 首单回收=CAC/(AOV*0.32)'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done;', stats['identity'])
print('STAGES =', STAGES)
print('DROPS =', DROPS, 'TOTAL_DROP =', TOTAL_DROP)
print('OVERALL act/pay/ship =', round(OVERALL_ACT * 100, 2), round(OVERALL_PAY * 100, 2), round(OVERALL_SHIP * 100, 2))
print('IMM regs =', IMM_REG_TOTAL)
print('BLEND cpa/cac/ltvpayback =', round(BLEND_CPA, 2), round(BLEND_CAC, 2), round(BLEND_LTV_PAYBACK, 2))
for e in sorted(ECON, key=lambda x: x['cac_rank']):
    print('ECON', e['code'], 'cac=%.0f' % e['cac'], 'ltvpay=%.2f' % e['ltv_payback'], e['verdict_ltv'])
