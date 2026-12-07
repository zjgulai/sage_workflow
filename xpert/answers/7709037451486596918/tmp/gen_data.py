#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037451486596918 生成门店排班方案（P2 meta_hit=false）
# 场景：棉朵BloomBaby 国内2直营旗舰店（SH-S01 上海旗舰店、CD-S01 成都旗舰店）
# 双12大促周（2025-12-08~2025-12-14，7天 × 3班次 × 2店 = 42个店日班次槽，24名员工，CNY口径）
# 产出：attachments/ 5份 + deliverables/ 1份（7工作表）+ tmp/stats.json
import json
import os
import sys

import numpy as np
import openpyxl
from scipy.optimize import Bounds, LinearConstraint, milp

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import autowidth, style_header, wrap_all, write_title  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037451486596918'
BRAND = '棉朵BloomBaby'
PERIOD = '2025-12-08 ~ 2025-12-14'
PRIOR_REF_DATE = '2025-12-07'

DAYS = [
    ('2025-12-08', '周一', '平峰蓄水', False),
    ('2025-12-09', '周二', '平峰蓄水', False),
    ('2025-12-10', '周三', '平峰蓄水', False),
    ('2025-12-11', '周四', '大促预热', False),
    ('2025-12-12', '周五', '双12正日', True),
    ('2025-12-13', '周六', '返场高峰', False),
    ('2025-12-14', '周日', '返场高峰', False),
]
DAY_DATES = [d[0] for d in DAYS]

SHIFTS = [
    dict(code='M', name='早班', window='09:00-18:00', span_h=9.0, meal_h=1.0, paid_h=8.0,
         meal_window='12:30-13:30（轮流用餐）',
         note='含09:00-10:00开店备货与日启盘点，需配置1名SM值班经理'),
    dict(code='D', name='中峰班', window='14:00-18:00', span_h=4.0, meal_h=0.0, paid_h=4.0,
         meal_window='无（≤4h不扣减）',
         note='午后客流与晚班交接高峰加强班；兼职员工仅可排本班次'),
    dict(code='E', name='晚班', window='13:30-22:30', span_h=9.0, meal_h=1.0, paid_h=8.0,
         meal_window='17:30-18:30（轮流用餐）',
         note='含22:00-22:30闭店封账与安防巡检，需配置1名SM值班经理；次日禁接M班'),
]
SHIFT_CODES = [s['code'] for s in SHIFTS]
SHIFT_MAP = {s['code']: s for s in SHIFTS}
SHIFT_HOURS = {s['code']: s['paid_h'] for s in SHIFTS}

ROLES = [
    dict(code='SM', name='值班经理', mandatory=True,
         desc='负责开闭店钥匙、POS日结封账、突发客诉授权与现场调度；M/E班刚性必配≥1人，不可无资质顶替'),
    dict(code='ADV', name='母婴顾问', mandatory=False,
         desc='负责奶粉/辅食/纸尿裤/出行大件导购与育儿咨询；需具备ADV母婴专业导购认证'),
    dict(code='POS', name='收银客服', mandatory=False,
         desc='负责收银核销、会员积分兑换、退换货登记与售后接待；需具备POS收银授权'),
    dict(code='OPS', name='理货O2O', mandatory=False,
         desc='负责货架补货陈列、效期批次巡检、O2O即时零售拣货打包与自提核销'),
]
ROLE_CODES = [r['code'] for r in ROLES]
ROLE_MAP = {r['code']: r for r in ROLES}

STORES = [
    dict(code='SH-S01', name='上海旗舰店', city='上海', mall='静安大悦城体验旗舰店',
         biz_hours='10:00-22:00', headcount=14, target_labor_band='6.0%~8.0%',
         daily_sales=[28000.0, 28000.0, 32000.0, 40000.0, 68000.0, 58000.0, 56000.0]),
    dict(code='CD-S01', name='成都旗舰店', city='成都', mall='春熙路IFS亲子旗舰店',
         biz_hours='10:00-22:00', headcount=10, target_labor_band='6.0%~8.0%',
         daily_sales=[18000.0, 18000.0, 20000.0, 27000.0, 48000.0, 41000.0, 38000.0]),
]
STORE_MAP = {s['code']: s for s in STORES}
STORE_CODES = [s['code'] for s in STORES]

# 24名员工原始输入：所属门店、用工类型、主岗/辅岗、基础时薪(CNY/h)、不可用窗口、已批请假单
# 口径：FT 社保福利系数=1.20，加班系数=1.50，周工时[32,48]；PT 系数=1.00，日<=4h(仅D)，周<=24h；TEMP 系数=1.00，周<=40h且不可SM
EMPLOYEES = [
    # --- SH-S01 上海旗舰店（14人：FT 9 + PT 3 + TEMP 2） ---
    dict(id='SH-E01', name='林致远', store='SH-S01', title='店长', etype='FT', base=60.0,
         roles=['SM', 'ADV', 'POS'], unavail={1: {'E'}}, leaves=[],
         unavail_note='12-09(周二)晚班参与华东区线上店长例会，E班不可用；12-07上周期休',
         prior_status='休'),
    dict(id='SH-E02', name='周婉清', store='SH-S01', title='副店长', etype='FT', base=48.0,
         roles=['SM', 'ADV', 'POS'], unavail={2: 'ALL'},
         leaves=[('LV-202512-001', 2, '年假', '已批准', '全天', '个人年假安排')],
         unavail_note='12-10(周三)已批年假全天不可用；12-07上周期M班',
         prior_status='M'),
    dict(id='SH-E03', name='陈思琪', store='SH-S01', title='资深值班主管', etype='FT', base=42.0,
         roles=['SM', 'ADV', 'OPS'], unavail={0: {'E'}}, leaves=[],
         unavail_note='12-08(周一)晚间家庭接送申报不可排E班；12-07上周期休',
         prior_status='休'),
    dict(id='SH-E04', name='吴佳妮', store='SH-S01', title='高级母婴顾问', etype='FT', base=36.0,
         roles=['ADV', 'POS'], unavail={}, leaves=[],
         unavail_note='全周可用；12-07上周期M班',
         prior_status='M'),
    dict(id='SH-E05', name='郑宇航', store='SH-S01', title='母婴顾问', etype='FT', base=34.0,
         roles=['ADV', 'POS', 'OPS'], unavail={0: 'ALL'},
         leaves=[('LV-202512-002', 0, '事假', '已批准', '全天', '办理个人居住证手续')],
         unavail_note='12-08(周一)已批事假全天不可用；12-07上周期休',
         prior_status='休'),
    dict(id='SH-E06', name='孙梦洁', store='SH-S01', title='母婴顾问', etype='FT', base=33.0,
         roles=['ADV', 'OPS'], unavail={3: {'M'}}, leaves=[],
         unavail_note='12-11(周四)上午公司体检申报M班不可用；12-07上周期D班',
         prior_status='D'),
    dict(id='SH-E07', name='马文博', store='SH-S01', title='资深收银客服', etype='FT', base=32.0,
         roles=['POS', 'OPS'], unavail={3: 'ALL'},
         leaves=[('LV-202512-003', 3, '病假', '已批准', '全天', '急性肠胃炎复诊病假')],
         unavail_note='12-11(周四)已批病假全天不可用；12-07上周期M班',
         prior_status='M'),
    dict(id='SH-E08', name='高雅婷', store='SH-S01', title='收银客服', etype='FT', base=31.0,
         roles=['POS', 'ADV', 'OPS'], unavail={}, leaves=[],
         unavail_note='全周可用；12-07上周期休',
         prior_status='休'),
    dict(id='SH-E09', name='许志强', store='SH-S01', title='资深理货O2O专员', etype='FT', base=29.0,
         roles=['OPS', 'POS'], unavail={}, leaves=[],
         unavail_note='全周可用；12-07上周期M班',
         prior_status='M'),
    dict(id='SH-E10', name='何欣怡', store='SH-S01', title='兼职母婴导购', etype='PT', base=27.0,
         roles=['ADV', 'POS'], unavail={1: 'ALL', 3: 'ALL'}, leaves=[],
         unavail_note='非全日制兼职仅可排D班；周二/周四高校排课全天不可用',
         prior_status='休'),
    dict(id='SH-E11', name='陆子轩', store='SH-S01', title='兼职收银员', etype='PT', base=26.0,
         roles=['POS', 'OPS'], unavail={0: 'ALL', 2: 'ALL'}, leaves=[],
         unavail_note='非全日制兼职仅可排D班；周一/周三高校排课全天不可用',
         prior_status='D'),
    dict(id='SH-E12', name='宋雨桐', store='SH-S01', title='兼职理货O2O', etype='PT', base=25.0,
         roles=['OPS'], unavail={0: 'ALL', 1: 'ALL'}, leaves=[],
         unavail_note='非全日制兼职仅可排D班；周一/周二不可用，周三~周日可用',
         prior_status='休'),
    dict(id='SH-E13', name='冯浩然', store='SH-S01', title='双12大促理货临促', etype='TEMP', base=30.0,
         roles=['OPS', 'POS'], unavail={0: 'ALL', 1: 'ALL', 2: 'ALL'}, leaves=[],
         unavail_note='大促外援协议期为12-11(周四)~12-14(周日)，周一~周三未驻店',
         prior_status='未驻店'),
    dict(id='SH-E14', name='邓若曦', store='SH-S01', title='双12大促收银导购临促', etype='TEMP', base=31.0,
         roles=['POS', 'ADV', 'OPS'], unavail={0: 'ALL', 1: 'ALL', 2: 'ALL'}, leaves=[],
         unavail_note='大促外援协议期为12-11(周四)~12-14(周日)，周一~周三未驻店',
         prior_status='未驻店'),

    # --- CD-S01 成都旗舰店（10人：FT 6 + PT 2 + TEMP 2） ---
    dict(id='CD-E01', name='唐明哲', store='CD-S01', title='店长', etype='FT', base=55.0,
         roles=['SM', 'ADV', 'POS'], unavail={1: {'M'}}, leaves=[],
         unavail_note='12-09(周二)早间西南区述职会议，M班不可用；12-07上周期休',
         prior_status='休'),
    dict(id='CD-E02', name='廖思语', store='CD-S01', title='副店长', etype='FT', base=44.0,
         roles=['SM', 'ADV', 'POS'], unavail={3: 'ALL'},
         leaves=[('LV-202512-004', 3, '年假', '已批准', '全天', '家人来蓉陪同休假')],
         unavail_note='12-11(周四)已批年假全天不可用；12-07上周期M班',
         prior_status='M'),
    dict(id='CD-E03', name='彭嘉伟', store='CD-S01', title='资深顾问(持SM授权)', etype='FT', base=38.0,
         roles=['ADV', 'SM', 'POS'], unavail={}, leaves=[],
         unavail_note='全周可用（已通过门店值班经理认证）；12-07上周期休',
         prior_status='休'),
    dict(id='CD-E04', name='袁小琪', store='CD-S01', title='母婴顾问', etype='FT', base=32.0,
         roles=['ADV', 'POS', 'OPS'], unavail={6: 'ALL'},
         leaves=[('LV-202512-005', 6, '年假', '已批准', '全天', '既定返乡探亲年假')],
         unavail_note='12-14(周日)已批年假全天不可用（周日ADV瓶颈诱因1）；12-07上周期M班',
         prior_status='M'),
    dict(id='CD-E05', name='谢文静', store='CD-S01', title='收银客服', etype='FT', base=30.0,
         roles=['POS', 'OPS'], unavail={}, leaves=[],
         unavail_note='全周可用；12-07上周期休',
         prior_status='休'),
    dict(id='CD-E06', name='曾俊杰', store='CD-S01', title='理货O2O专员', etype='FT', base=28.0,
         roles=['OPS', 'POS'], unavail={}, leaves=[],
         unavail_note='全周可用；12-07上周期D班',
         prior_status='D'),
    dict(id='CD-E07', name='蒋美琳', store='CD-S01', title='兼职母婴顾问', etype='PT', base=26.0,
         roles=['ADV', 'POS'], unavail={0: 'ALL', 2: 'ALL', 6: 'ALL'}, leaves=[],
         unavail_note='非全日制兼职仅可排D班；周一/周三/周日(家庭日)不可用（周日ADV瓶颈诱因2）',
         prior_status='休'),
    dict(id='CD-E08', name='钟志远', store='CD-S01', title='兼职理货O2O', etype='PT', base=24.0,
         roles=['OPS'], unavail={1: 'ALL', 3: 'ALL'}, leaves=[],
         unavail_note='非全日制兼职仅可排D班；周二/周四校内实训全天不可用',
         prior_status='D'),
    dict(id='CD-E09', name='罗佳豪', store='CD-S01', title='双12大促理货临促', etype='TEMP', base=29.0,
         roles=['OPS', 'POS'], unavail={0: 'ALL', 1: 'ALL', 2: 'ALL'}, leaves=[],
         unavail_note='大促外援协议期为12-11(周四)~12-14(周日)，周一~周三未驻店',
         prior_status='未驻店'),
    dict(id='CD-E10', name='范舒婷', store='CD-S01', title='双12大促收银临促', etype='TEMP', base=30.0,
         roles=['POS', 'OPS'], unavail={0: 'ALL', 1: 'ALL', 2: 'ALL'}, leaves=[],
         unavail_note='大促外援协议期为12-11(周四)~12-14(周日)，周一~周三未驻店；无ADV资质',
         prior_status='未驻店'),
]
EMP_MAP = {e['id']: e for e in EMPLOYEES}

# 42槽位分岗位需求（由前置分时岗位需求模块输入）: (SM, ADV, POS, OPS)
DEMAND = {
    'SH-S01': {
        0: {'M': (1, 1, 1, 0), 'D': (0, 1, 0, 0), 'E': (1, 1, 0, 1)},
        1: {'M': (1, 1, 0, 1), 'D': (0, 0, 1, 0), 'E': (1, 1, 1, 0)},
        2: {'M': (1, 1, 0, 1), 'D': (0, 1, 0, 1), 'E': (1, 0, 1, 1)},
        3: {'M': (1, 1, 0, 1), 'D': (0, 0, 1, 2), 'E': (1, 1, 1, 1)},
        4: {'M': (1, 2, 1, 1), 'D': (0, 1, 1, 1), 'E': (1, 1, 1, 2)},
        5: {'M': (1, 1, 1, 1), 'D': (0, 1, 1, 1), 'E': (1, 2, 1, 1)},
        6: {'M': (1, 1, 1, 1), 'D': (0, 1, 1, 1), 'E': (1, 1, 1, 1)},
    },
    'CD-S01': {
        0: {'M': (1, 1, 0, 0), 'D': (0, 0, 0, 1), 'E': (1, 0, 1, 0)},
        1: {'M': (1, 0, 1, 0), 'D': (0, 1, 0, 0), 'E': (1, 0, 0, 1)},
        2: {'M': (1, 1, 0, 0), 'D': (0, 0, 0, 1), 'E': (1, 0, 1, 0)},
        3: {'M': (1, 0, 1, 1), 'D': (0, 1, 0, 0), 'E': (1, 0, 1, 1)},
        4: {'M': (1, 1, 1, 1), 'D': (0, 1, 0, 1), 'E': (1, 1, 1, 1)},
        5: {'M': (1, 1, 1, 1), 'D': (0, 1, 0, 1), 'E': (1, 1, 1, 1)},
        6: {'M': (1, 0, 1, 1), 'D': (0, 2, 0, 1), 'E': (1, 0, 1, 1)},
    },
}

SOCIAL_COEF = {'FT': 1.20, 'PT': 1.00, 'TEMP': 1.00}
OT_COEF = 1.50
PROMO_BONUS_PER_H = 5.00  # 2025-12-12 双12正日每工作小时额外激励 5.00 CNY/h
PROMO_DAY_IDX = 4         # 2025-12-12


def reg_rate(e):
    return round(e['base'] * SOCIAL_COEF[e['etype']], 2)


def ot_rate(e):
    return round(e['base'] * OT_COEF, 2) if e['etype'] == 'FT' else None


def can_work(e, d, s, r):
    if r not in e['roles']:
        return False
    if e['etype'] == 'PT' and s != 'D':
        return False
    if e['etype'] == 'TEMP' and r == 'SM':
        return False
    u = e['unavail'].get(d)
    if u == 'ALL':
        return False
    if isinstance(u, set) and s in u:
        return False
    return True


def avail_label(e, d):
    u = e['unavail'].get(d)
    if u == 'ALL':
        if e['leaves'] and any(lv[1] == d for lv in e['leaves']):
            lv = next(lv for lv in e['leaves'] if lv[1] == d)
            return f'不可用({lv[2]})'
        if e['etype'] == 'TEMP':
            return '不可用(未驻店)'
        if e['id'] == 'CD-E07' and d == 6:
            return '不可用(家庭日)'
        return '不可用(课业)'
    if e['etype'] == 'PT':
        return '仅D可用'
    if isinstance(u, set):
        avail_s = [s for s in SHIFT_CODES if s not in u]
        blocked = '/'.join(sorted(u))
        return f"仅{'/'.join(avail_s)}({blocked}避让)"
    return 'M/D/E可用'


# ============================================================
# MILP 求解器：严格按 L1~L8 硬边界 + 最大工时/槽位满足率 + 最小人力成本
# ============================================================
def solve_schedule(use_tie_breaker=True):
    x_vars, x_map = [], {}
    for ei, e in enumerate(EMPLOYEES):
        for d in range(7):
            for si, s in enumerate(SHIFT_CODES):
                for ri, r in enumerate(ROLE_CODES):
                    if can_work(e, d, s, r):
                        x_map[(ei, d, si, ri)] = len(x_vars)
                        x_vars.append((ei, d, si, ri))

    ot_start = len(x_vars)
    n_emp = len(EMPLOYEES)
    gap_vars, gap_map = [], {}
    for st in STORE_CODES:
        for d in range(7):
            for si, s in enumerate(SHIFT_CODES):
                for ri, r in enumerate(ROLE_CODES):
                    req = DEMAND[st][d][s][ri]
                    if req > 0:
                        gap_map[(st, d, si, ri)] = ot_start + n_emp + len(gap_vars)
                        gap_vars.append((st, d, si, ri))

    n_vars = ot_start + n_emp + len(gap_vars)
    c = np.zeros(n_vars)
    for idx, (ei, d, si, ri) in enumerate(x_vars):
        e = EMPLOYEES[ei]
        h = SHIFT_HOURS[SHIFT_CODES[si]]
        bonus = PROMO_BONUS_PER_H if d == PROMO_DAY_IDX else 0.0
        tie = (0.0 if ROLE_CODES[ri] == e['roles'][0] else 0.001) if use_tie_breaker else 0.0
        c[idx] = h * (reg_rate(e) + bonus) + tie

    for ei, e in enumerate(EMPLOYEES):
        if e['etype'] == 'FT':
            c[ot_start + ei] = ot_rate(e) - reg_rate(e)

    for g_idx, (st, d, si, ri) in enumerate(gap_vars):
        idx = ot_start + n_emp + g_idx
        h = SHIFT_HOURS[SHIFT_CODES[si]]
        c[idx] = 100000.0 * h

    integrality = np.zeros(n_vars)
    integrality[:ot_start] = 1
    integrality[ot_start + n_emp:] = 1

    lb = np.zeros(n_vars)
    ub = np.ones(n_vars)
    for ei, e in enumerate(EMPLOYEES):
        ub[ot_start + ei] = 8.0 if e['etype'] == 'FT' else 0.0
    for g_idx, (st, d, si, ri) in enumerate(gap_vars):
        req = DEMAND[st][d][SHIFT_CODES[si]][ri]
        ub[ot_start + n_emp + g_idx] = 0 if ROLE_CODES[ri] == 'SM' else req

    rows, lhs, rhs = [], [], []

    def add_con(coeffs, lo, hi):
        row = np.zeros(n_vars)
        for k, v in coeffs.items():
            row[k] = v
        rows.append(row)
        lhs.append(lo)
        rhs.append(hi)

    # 需求覆盖：实排 + 缺口 = 需求（SM 缺口上限为 0）
    for (st, d, si, ri), g_idx in gap_map.items():
        req = DEMAND[st][d][SHIFT_CODES[si]][ri]
        coeffs = {g_idx: 1.0}
        for ei, e in enumerate(EMPLOYEES):
            if e['store'] == st and (ei, d, si, ri) in x_map:
                coeffs[x_map[(ei, d, si, ri)]] = 1.0
        add_con(coeffs, req, req)

    # L1: 每人每日最多 1 个班次 1 个岗位
    for ei in range(n_emp):
        for d in range(7):
            coeffs = {x_map[(ei, d, si, ri)]: 1.0
                      for si in range(3) for ri in range(4)
                      if (ei, d, si, ri) in x_map}
            if coeffs:
                add_con(coeffs, 0, 1)

    # L2: 跨日间隔 >= 11h（前日 E 班次日禁接 M 班）
    for ei in range(n_emp):
        for d in range(6):
            coeffs = {}
            for ri in range(4):
                if (ei, d, 2, ri) in x_map:
                    coeffs[x_map[(ei, d, 2, ri)]] = 1.0
                if (ei, d + 1, 0, ri) in x_map:
                    coeffs[x_map[(ei, d + 1, 0, ri)]] = 1.0
            if coeffs:
                add_con(coeffs, 0, 1)

    # L3: 连续工作 <= 6 天（7天内至少休1天）
    for ei in range(n_emp):
        coeffs = {x_map[(ei, d, si, ri)]: 1.0
                  for d in range(7) for si in range(3) for ri in range(4)
                  if (ei, d, si, ri) in x_map}
        if coeffs:
            add_con(coeffs, 0, 6)

    # L4/L5/L6: 周工时范围与加班定义
    for ei, e in enumerate(EMPLOYEES):
        coeffs = {x_map[(ei, d, si, ri)]: SHIFT_HOURS[SHIFT_CODES[si]]
                  for d in range(7) for si in range(3) for ri in range(4)
                  if (ei, d, si, ri) in x_map}
        if e['etype'] == 'FT':
            add_con(coeffs, 32.0, 48.0)
            c2 = dict(coeffs)
            c2[ot_start + ei] = -1.0
            add_con(c2, -1e9, 40.0)
        elif e['etype'] == 'PT':
            add_con(coeffs, 0.0, 24.0)
        else:
            add_con(coeffs, 0.0, 40.0)

    res = milp(c=c, integrality=integrality, bounds=Bounds(lb, ub),
               constraints=LinearConstraint(np.array(rows), lhs, rhs))
    assert res.success, f'MILP failed: {res.message}'

    sol = res.x
    assignments = {}  # (ei, d) -> (shift_code, role_code)
    for (ei, d, si, ri), idx in x_map.items():
        if int(round(sol[idx])) == 1:
            assert (ei, d) not in assignments
            assignments[(ei, d)] = (SHIFT_CODES[si], ROLE_CODES[ri])

    gaps = {}  # (st, d, s_code, r_code) -> int
    for (st, d, si, ri), g_idx in gap_map.items():
        gv = int(round(sol[g_idx]))
        if gv > 0:
            gaps[(st, d, SHIFT_CODES[si], ROLE_CODES[ri])] = gv

    return assignments, gaps, res.fun


ASSIGNMENTS, GAPS, OBJ_WITH_TIE = solve_schedule(use_tie_breaker=True)
_, _, PURE_OPT_OBJ = solve_schedule(use_tie_breaker=False)


# ============================================================
# 逐人逐日核算与 L1~L8 硬规则独立审计
# ============================================================
def compute_ledgers():
    emp_rows = []
    shift_records = []
    daily_cost_map = {(st, d): dict(headcount=0, hours=0.0, ot_hours=0.0,
                                    reg_cost=0.0, ot_cost=0.0, promo_cost=0.0, total_cost=0.0)
                      for st in STORE_CODES for d in range(7)}

    for ei, e in enumerate(EMPLOYEES):
        st = e['store']
        cum_h = 0.0
        reg_h_tot = 0.0
        ot_h_tot = 0.0
        promo_h_tot = 0.0
        reg_cost_tot = 0.0
        ot_cost_tot = 0.0
        promo_cost_tot = 0.0
        prim_cnt = 0
        shift_cnt = 0
        work_days = []
        min_gap_h = None

        # 先检查上周期末 (12-07) 与周一 (12-08) 间隔
        if (ei, 0) in ASSIGNMENTS and e['prior_status'] == 'E':
            raise AssertionError(f"{e['id']} 周一排了 {ASSIGNMENTS[(ei,0)][0]} 与上周期E冲突")

        prev_end = None
        for d in range(7):
            if (ei, d) not in ASSIGNMENTS:
                prev_end = None
                continue
            sc, rc = ASSIGNMENTS[(ei, d)]
            h = SHIFT_HOURS[sc]
            shift_cnt += 1
            work_days.append(d)
            if rc == e['roles'][0]:
                prim_cnt += 1

            # L8 资质硬校验
            assert rc in e['roles'], f"L8 violation: {e['id']} on {DAY_DATES[d]} role {rc}"
            # L5 兼职日上限
            if e['etype'] == 'PT':
                assert sc == 'D' and h <= 4.0, f"L5 daily violation: {e['id']} {sc}"
            # L6 临促不可 SM
            if e['etype'] == 'TEMP':
                assert rc != 'SM' and h <= 8.0, f"L6 violation: {e['id']} {rc}"
            # L7 可用时段/请假校验
            u = e['unavail'].get(d)
            assert u != 'ALL' and not (isinstance(u, set) and sc in u), f"L7 violation: {e['id']} d={d} {sc}"

            # L2 跨日间隔校验
            start_h = {'M': 9.0, 'D': 14.0, 'E': 13.5}[sc]
            end_h = {'M': 18.0, 'D': 18.0, 'E': 22.5}[sc]
            if prev_end is not None:
                gap_h = (24.0 - prev_end) + start_h
                assert gap_h >= 11.0, f"L2 violation: {e['id']} d={d} gap={gap_h}"
                min_gap_h = gap_h if min_gap_h is None else min(min_gap_h, gap_h)
            prev_end = end_h

            # 按时间顺序拆分当班常规工时与周加班工时（>40h 部分）
            prev_cum = cum_h
            cum_h += h
            if e['etype'] == 'FT':
                day_reg_h = max(0.0, min(40.0, cum_h) - prev_cum)
                day_ot_h = h - day_reg_h
            else:
                day_reg_h = h
                day_ot_h = 0.0

            day_reg_c = round(day_reg_h * reg_rate(e), 2)
            day_ot_c = round(day_ot_h * (ot_rate(e) or 0.0), 2)
            day_promo_h = h if d == PROMO_DAY_IDX else 0.0
            day_promo_c = round(day_promo_h * PROMO_BONUS_PER_H, 2)
            day_tot_c = round(day_reg_c + day_ot_c + day_promo_c, 2)

            reg_h_tot += day_reg_h
            ot_h_tot += day_ot_h
            promo_h_tot += day_promo_h
            reg_cost_tot = round(reg_cost_tot + day_reg_c, 2)
            ot_cost_tot = round(ot_cost_tot + day_ot_c, 2)
            promo_cost_tot = round(promo_cost_tot + day_promo_c, 2)

            dc = daily_cost_map[(st, d)]
            dc['headcount'] += 1
            dc['hours'] += h
            dc['ot_hours'] += day_ot_h
            dc['reg_cost'] = round(dc['reg_cost'] + day_reg_c, 2)
            dc['ot_cost'] = round(dc['ot_cost'] + day_ot_c, 2)
            dc['promo_cost'] = round(dc['promo_cost'] + day_promo_c, 2)
            dc['total_cost'] = round(dc['total_cost'] + day_tot_c, 2)

            shift_records.append(dict(
                store=st, date=DAY_DATES[d], weekday=DAYS[d][1], day_idx=d,
                shift=sc, shift_name=SHIFT_MAP[sc]['name'], window=SHIFT_MAP[sc]['window'],
                emp_id=e['id'], name=e['name'], etype=e['etype'],
                primary_role=e['roles'][0], assigned_role=rc,
                is_primary='是' if rc == e['roles'][0] else '否',
                hours=h, is_promo_day='是' if d == PROMO_DAY_IDX else '否',
                cum_hours=cum_h, day_reg_h=day_reg_h, day_ot_h=day_ot_h,
                reg_cost=day_reg_c, ot_cost=day_ot_c, promo_cost=day_promo_c, total_cost=day_tot_c,
            ))

        # L3 连续工作天数计算
        max_consec = 0
        cur_consec = 0
        for d in range(7):
            if (ei, d) in ASSIGNMENTS:
                cur_consec += 1
                max_consec = max(max_consec, cur_consec)
            else:
                cur_consec = 0
        assert max_consec <= 6, f"L3 violation: {e['id']} max_consec={max_consec}"

        # L4/L5/L6 周工时校验
        if e['etype'] == 'FT':
            assert 32.0 <= cum_h <= 48.0, f"L4 violation: {e['id']} hours={cum_h}"
        elif e['etype'] == 'PT':
            assert cum_h <= 24.0 and ot_h_tot == 0.0, f"L5 weekly violation: {e['id']} hours={cum_h}"
        else:
            assert cum_h <= 40.0 and ot_h_tot == 0.0, f"L6 weekly violation: {e['id']} hours={cum_h}"

        tot_c = round(reg_cost_tot + ot_cost_tot + promo_cost_tot, 2)
        emp_rows.append(dict(
            id=e['id'], name=e['name'], store=st, title=e['title'], etype=e['etype'],
            primary_role=e['roles'][0], roles='/'.join(e['roles']),
            base=e['base'], reg_rate=reg_rate(e), ot_rate=ot_rate(e),
            shift_cnt=shift_cnt, total_h=cum_h, reg_h=reg_h_tot, ot_h=ot_h_tot,
            promo_h=promo_h_tot, prim_cnt=prim_cnt,
            reg_cost=reg_cost_tot, ot_cost=ot_cost_tot, promo_cost=promo_cost_tot,
            total_cost=tot_c, max_consec=max_consec,
            min_gap_h=min_gap_h if min_gap_h is not None else 24.0,
        ))

    # 验证纯成本全局最优性
    total_cny = round(sum(r['total_cost'] for r in emp_rows), 2)
    total_gap_h = sum(GAPS[(st, d, sc, rc)] * SHIFT_HOURS[sc]
                      for (st, d, sc, rc) in GAPS)
    assert abs(total_gap_h * 100000.0 + total_cny - PURE_OPT_OBJ) < 1e-4, \
        f"Optimality mismatch: {total_gap_h * 100000 + total_cny} vs {PURE_OPT_OBJ}"

    return emp_rows, shift_records, daily_cost_map


EMP_LEDGER, SHIFT_RECORDS, DAILY_COST = compute_ledgers()


def write_table(wb, sheet_name, title, headers, rows, widths):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


# ============================================================
# 生成 5 份输入附件
# ============================================================
def generate_attachments():
    # ---------- 附件01 门店档案与班次模板 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    st_rows = []
    for st in STORES:
        sales_sum = sum(st['daily_sales'])
        ft_cnt = sum(1 for e in EMPLOYEES if e['store'] == st['code'] and e['etype'] == 'FT')
        pt_cnt = sum(1 for e in EMPLOYEES if e['store'] == st['code'] and e['etype'] == 'PT')
        tp_cnt = sum(1 for e in EMPLOYEES if e['store'] == st['code'] and e['etype'] == 'TEMP')
        st_rows.append([st['code'], st['name'], st['city'], st['mall'], st['biz_hours'],
                        st['headcount'], ft_cnt, pt_cnt, tp_cnt,
                        round(sales_sum, 2), st['target_labor_band']])
    st_rows.append(['双店合计', '国内直营双旗舰店', '-', '-', '10:00-22:00',
                    len(EMPLOYEES),
                    sum(1 for e in EMPLOYEES if e['etype'] == 'FT'),
                    sum(1 for e in EMPLOYEES if e['etype'] == 'PT'),
                    sum(1 for e in EMPLOYEES if e['etype'] == 'TEMP'),
                    round(sum(sum(s['daily_sales']) for s in STORES), 2), '6.0%~8.0%'])
    write_table(wb, '门店档案与销售预测', f'{BRAND} 国内2直营旗舰店档案与双12周预估销售额（CNY）',
                ['门店编码', '门店名称', '城市', '门店位置', '营业时间',
                 '编制总人数', '全职FT', '兼职PT', '大促临促TEMP', '双12周预估销售额CNY', 'Labor%管控目标'],
                st_rows, [12, 14, 8, 24, 14, 12, 10, 10, 14, 20, 16])

    ds_rows = []
    for st in STORES:
        for d_idx, (dt, wk, tag, is_p) in enumerate(DAYS):
            ds_rows.append([st['code'], st['name'], dt, wk, tag,
                            '是' if is_p else '否', round(st['daily_sales'][d_idx], 2)])
    write_table(wb, '分日销售预测明细', f'双12大促周（{PERIOD}）分店分日预估不含税销售额（CNY）',
                ['门店编码', '门店名称', '日期', '星期', '大促阶段', '是否双12正日', '预估不含税销售额CNY'],
                ds_rows, [12, 14, 14, 8, 12, 14, 22])

    sh_rows = [[s['code'], s['name'], s['window'], s['span_h'], s['meal_h'], s['paid_h'],
                s['meal_window'], s['note']] for s in SHIFTS]
    write_table(wb, '标准班次模板', '门店标准三班次模板与跨班间隔校验基准',
                ['班次编码', '班次名称', '出勤时段', '跨度时长h', '无薪用餐h', '计薪工时h', '用餐安排', '职责与约束说明'],
                sh_rows, [10, 10, 14, 12, 12, 12, 24, 54])

    rl_rows = [[r['code'], r['name'], '是（M/E班刚性100%满足）' if r['mandatory'] else '否（按最大化满足率优化）', r['desc']]
               for r in ROLES]
    write_table(wb, '岗位定义与资质说明', '门店四大核心岗位定义与资质硬门槛',
                ['岗位编码', '岗位名称', '是否开闭店刚性岗', '岗位职责与资质边界'],
                rl_rows, [12, 14, 26, 72])
    wb.save(os.path.join(ATT, '附件01_门店档案与班次模板.xlsx'))

    # ---------- 附件02 员工花名册与薪资口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ros_rows = []
    for e in EMPLOYEES:
        aux = [ROLE_MAP[r]['name'] + f'({r})' for r in e['roles'][1:]]
        ros_rows.append([e['id'], e['name'], e['store'], STORE_MAP[e['store']]['name'],
                         e['title'], e['etype'],
                         f"{ROLE_MAP[e['roles'][0]]['name']}({e['roles'][0]})",
                         '、'.join(aux) if aux else '无',
                         '/'.join(e['roles']), e['prior_status']])
    write_table(wb, '员工花名册与技能矩阵', f'{BRAND} 双12周门店花名册与技能资质矩阵（共24人）',
                ['员工ID', '姓名', '所属门店', '门店名称', '职务', '用工类型',
                 '主岗', '可胜任辅岗', '可排岗位编码集', f'上周期末({PRIOR_REF_DATE})状态'],
                ros_rows, [10, 10, 10, 14, 20, 10, 18, 28, 16, 18])

    pay_rows = []
    for e in EMPLOYEES:
        w_min = 32.0 if e['etype'] == 'FT' else 0.0
        w_std = 40.0 if e['etype'] == 'FT' else (24.0 if e['etype'] == 'PT' else 40.0)
        w_max = 48.0 if e['etype'] == 'FT' else (24.0 if e['etype'] == 'PT' else 40.0)
        d_max = 8.0 if e['etype'] != 'PT' else 4.0
        pay_rows.append([e['id'], e['name'], e['store'], e['etype'], e['base'],
                         SOCIAL_COEF[e['etype']], reg_rate(e),
                         OT_COEF if e['etype'] == 'FT' else '不适用',
                         ot_rate(e) if ot_rate(e) is not None else '禁止加班',
                         PROMO_BONUS_PER_H, w_min, w_std, w_max, d_max])
    write_table(wb, '薪酬与工时成本口径', '员工基础时薪、社保系数、加班时薪与工时边界（CNY）',
                ['员工ID', '姓名', '门店', '用工类型', '基础时薪CNY', '福利摊销系数',
                 '常规综合时薪CNY', '加班倍率', '加班时薪CNY', '12-12正日激励CNY/h',
                 '周工时下限h', '周标准工时h', '周工时上限h', '日工时上限h'],
                pay_rows, [10, 10, 10, 10, 14, 14, 16, 10, 14, 18, 12, 12, 12, 12])

    sum_rows = []
    for st_c in STORE_CODES:
        for et in ['FT', 'PT', 'TEMP']:
            sub = [e for e in EMPLOYEES if e['store'] == st_c and e['etype'] == et]
            avg_base = round(sum(e['base'] for e in sub) / len(sub), 2)
            avg_reg = round(sum(reg_rate(e) for e in sub) / len(sub), 2)
            sum_rows.append([st_c, STORE_MAP[st_c]['name'], et, len(sub), avg_base, avg_reg,
                             round(sum(e['base'] for e in sub), 2)])
    write_table(wb, '薪资结构汇总', '分门店分用工类型人员与平均时薪结构',
                ['门店编码', '门店名称', '用工类型', '人数', '平均基础时薪CNY', '平均常规综合时薪CNY', '基础时薪和CNY'],
                sum_rows, [12, 14, 10, 8, 16, 20, 16])
    wb.save(os.path.join(ATT, '附件02_员工花名册与薪资口径.xlsx'))

    # ---------- 附件03 可用时段申报与请假表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    av_rows = []
    lv_rows = []
    for e in EMPLOYEES:
        row = [e['id'], e['name'], e['store'], e['etype'], '已提交核验']
        for d in range(7):
            row.append(avail_label(e, d))
        row.append(e['unavail_note'])
        av_rows.append(row)

        # 拆解请假单与不可用明细
        for lv in e['leaves']:
            lv_id, d_idx, ltype, status, span, reason = lv
            lv_rows.append([lv_id, e['id'], e['name'], e['store'], e['etype'],
                            DAY_DATES[d_idx], DAYS[d_idx][1], ltype, status, span, reason])
        if not e['leaves'] and e['unavail']:
            for d_idx, uval in sorted(e['unavail'].items()):
                span = '全天不可用' if uval == 'ALL' else f"{'/'.join(sorted(uval))}班不可用"
                ltype = '未驻店期' if e['etype'] == 'TEMP' else ('兼职可用时段限制' if e['etype'] == 'PT' else '特定班次避让申报')
                lv_rows.append([f'AV-{e["id"]}-D{d_idx+1}', e['id'], e['name'], e['store'], e['etype'],
                                DAY_DATES[d_idx], DAYS[d_idx][1], ltype, '已核验生效', span, e['unavail_note']])

    write_table(wb, '员工可用时段矩阵', f'24名员工双12周（{PERIOD}）可用时段申报矩阵',
                ['员工ID', '姓名', '门店', '用工类型', '申报状态'] +
                [f'{dt}({wk})' for dt, wk, _, _ in DAYS] + ['备注说明'],
                av_rows, [10, 10, 10, 10, 12] + [16] * 7 + [48])
    write_table(wb, '不可用与请假审批明细', '已批请假单与时段不可用申报明细表',
                ['单据编号', '员工ID', '姓名', '门店', '用工类型', '日期', '星期', '类型', '审批状态', '影响时段', '事由与说明'],
                lv_rows, [16, 10, 10, 10, 10, 14, 8, 16, 12, 16, 48])
    write_table(wb, '可用时段核验口径', '可用时段与请假拦截规则说明',
                ['项目', '口径说明'], [
                    ['L7硬拦截', '已批准请假（年假/病假/事假）与申报不可用时段严禁安排任何班次'],
                    ['兼职约束', '非全日制兼职（PT）单日工时上限4h，故在可用日仅可安排D班（14:00-18:00），不可安排M/E班'],
                    ['临促驻店期', '4名双12大促临促（SH-E13/E14、CD-E09/E10）协议驻店周期为12-11(周四)~12-14(周日)'],
                    ['跨周衔接基准', f'截至上周期末（{PRIOR_REF_DATE}），所有员工均未排E晚班且连续天数已轮休清零，周一早班无跨周L2/L3冲突'],
                ], [18, 92])
    wb.save(os.path.join(ATT, '附件03_可用时段申报与请假表.xlsx'))

    # ---------- 附件04 双12周42槽分岗位需求表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    slot_rows = []
    sd_rows = []
    role_sum = {(st, r): [0, 0.0] for st in STORE_CODES for r in ROLE_CODES}
    slot_no = 1
    for st in STORE_CODES:
        for d in range(7):
            dt, wk, tag, _ = DAYS[d]
            day_p = 0
            day_h = 0.0
            for sc in SHIFT_CODES:
                req = DEMAND[st][d][sc]
                sm_r, adv_r, pos_r, ops_r = req
                tot_p = sum(req)
                sh_h = SHIFT_HOURS[sc]
                tot_h = tot_p * sh_h
                day_p += tot_p
                day_h += tot_h
                for ri, r in enumerate(ROLE_CODES):
                    role_sum[(st, r)][0] += req[ri]
                    role_sum[(st, r)][1] += req[ri] * sh_h
                slot_rows.append([f'S{slot_no:02d}', st, STORE_MAP[st]['name'], dt, wk,
                                  sc, SHIFT_MAP[sc]['name'], SHIFT_MAP[sc]['window'], sh_h,
                                  sm_r, adv_r, pos_r, ops_r, tot_p, tot_h, tag])
                slot_no += 1
            sd_rows.append([st, STORE_MAP[st]['name'], dt, wk, tag, day_p, day_h])

    # 门店汇总与双店总计
    for st in STORE_CODES:
        sp = sum(r[5] for r in sd_rows if r[0] == st)
        sh = sum(r[6] for r in sd_rows if r[0] == st)
        sd_rows.append([st, STORE_MAP[st]['name'], '全周小计', '7天', '-', sp, sh])
    sd_rows.append(['ALL', '双店合计', '2025-12-08~14', '42槽', '双12大促周',
                    sum(r[13] for r in slot_rows), sum(r[14] for r in slot_rows)])

    write_table(wb, '42槽分岗位需求明细', f'双12大促周（{PERIOD}）双店42个店日班次槽分岗位需求明细',
                ['槽位编号', '门店编码', '门店名称', '日期', '星期', '班次', '班次名称', '出勤时段', '单班工时h',
                 'SM需求', 'ADV需求', 'POS需求', 'OPS需求', '槽位需求总人次', '槽位需求总工时h', '客流阶段'],
                slot_rows, [10, 10, 14, 12, 8, 8, 10, 14, 10, 10, 10, 10, 10, 14, 16, 12])
    write_table(wb, '分店分日汇总', '分门店分日需求人次与需求工时汇总',
                ['门店编码', '门店名称', '日期', '星期', '客流阶段', '日需求总人次', '日需求总工时h'],
                sd_rows, [12, 14, 16, 8, 14, 14, 16])
    rs_rows = []
    for st in STORE_CODES:
        for r in ROLE_CODES:
            p, h = role_sum[(st, r)]
            rs_rows.append([st, STORE_MAP[st]['name'], r, ROLE_MAP[r]['name'], p, h])
    write_table(wb, '分岗位需求汇总', '分门店分岗位双12周需求人次与工时汇总',
                ['门店编码', '门店名称', '岗位编码', '岗位名称', '周需求人次', '周需求工时h'],
                rs_rows, [12, 14, 10, 14, 12, 14])
    wb.save(os.path.join(ATT, '附件04_双12周42槽分岗位需求表.xlsx'))

    # ---------- 附件05 排班约束与规则参数 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    hard_rules = [
        ['L1', '单日单班硬上限', '每人每天最多排1个班次，且在同一班次只能担任1个岗位（禁止双班与一岗兼计两人次）', '单日班数≤1；角色数≤1', '硬约束·0容忍'],
        ['L2', '跨日最小休息间隔', '前一日下班至次日上班间隔必须≥11.0h；按标准模板，前日E班（22:30结束）次日禁接M班（09:00开始，仅10.5h）', '间隔≥11.0h（E→次日M禁止）', '硬约束·0容忍'],
        ['L3', '连续工作天数上限', '大促周（7天）内单人连续在岗天数不得超过6天，即每名员工至少安排1天完整轮休', '连续工作天数≤6天', '硬约束·0容忍'],
        ['L4', '全职工时与加班上限', '全职（FT）周保底工时≥32.0h；周标准工时40.0h，超出部分按1.50x计加班；周工时硬上限48.0h（最多8.0h加班）', '32.0h≤FT周工时≤48.0h', '硬约束·0容忍'],
        ['L5', '非全日制兼职红线', '兼职（PT）单日工时上限4.0h（仅可排D班，严禁M/E班），周工时上限24.0h，严禁产生加班', 'PT仅D班；周工时≤24.0h', '硬约束·0容忍'],
        ['L6', '大促临促边界', '大促临促（TEMP）单日≤8.0h，周工时硬上限40.0h（禁止加班），且不得担任值班经理（SM）岗位', 'TEMP周工时≤40.0h；禁SM', '硬约束·0容忍'],
        ['L7', '门店归属与可用时段', '员工仅可在所属门店排班（不跨城借调）；已批请假与声明不可用时段严禁排班', '同店排班；请假/不可用=0排班', '硬约束·0容忍'],
        ['L8', '技能资质硬匹配', '仅当员工主岗或可胜任辅岗包含目标岗位时方可排班，严禁无资质跨岗顶替；M/E班SM岗必须100%满配', '资质命中=100%；SM缺口=0', '硬约束·0容忍'],
    ]
    write_table(wb, '排班硬约束规则L1至L8', '门店排班劳动法规与业务硬边界（L1~L8）',
                ['规则编号', '规则名称', '规则正文与执行细则', '刚性参数阈值', '约束级别'],
                hard_rules, [10, 20, 74, 26, 16])

    cost_rules = [
        ['C1', '常规工时有效成本单价', '全职（FT）福利摊销系数=1.20，常规综合时薪=基础时薪×1.20；兼职（PT）与临促（TEMP）系数=1.00，常规综合时薪=基础时薪', 'FT×1.20 / PT×1.00 / TEMP×1.00'],
        ['C2', '周加班薪酬系数', '仅全职员工周累计工时超出40.0h部分计为加班，加班时薪=基础时薪×1.50（不重复叠加1.20福利系数）；PT与TEMP禁止加班', '加班工时=max(0, 周工时-40)；倍率1.50'],
        ['C3', '双12大促正日激励', '2025-12-12（周五）双12大促正日所有出勤班次按实际计薪工时额外补贴5.00 CNY/h（8h班+40元，4h班+20元），与常规/加班薪酬独立叠加', '12-12出勤工时×5.00 CNY/h'],
        ['C4', '汇总口径与日度归集', '周总人力成本=常规成本+加班成本+双12激励；加班占比列明工时口径（加班工时÷总工时）与成本口径（加班成本÷总成本）；日度加班成本按周一至周日时间顺序归集至突破40h阈值的对应工作日；Labor%=总人力成本÷预估不含税销售额', '双口径透明可复算'],
    ]
    write_table(wb, '成本参数与计算口径C1至C4', 'CNY薪酬成本系数与汇总口径定义（C1~C4）',
                ['参数编号', '参数名称', '计算规则与业务口径', '公式/系数'],
                cost_rules, [10, 22, 82, 34])

    opt_rules = [
        ['O1', '第一优先级：硬约束零违约', '排班方案必须100%满足 L1~L8 全部硬规则，且每店每日 M/E 班 SM 值班经理必须100%足额配置。'],
        ['O2', '第二优先级：最大化有效工时与槽位满足', '在L1~L8零违约前提下，最大化全周有效排班工时与槽位满足率；若客观存在不可消除的硬缺口，须精确锁定缺口槽位与根因并给出补位方案。'],
        ['O3', '第三优先级：最小化周总人力成本', '在最大可行满足率下求解全局最低周总人力成本（CNY）；同等最低成本下优先安排员工担任主岗以减少跨岗顶班、控制高薪低配浪费。'],
    ]
    write_table(wb, '优化目标与交付校验字典O1至O3', '三层字典序优化目标与交付底稿核验要求',
                ['目标编号', '优化层级', '求解准则与交付要求'],
                opt_rules, [10, 28, 92])
    wb.save(os.path.join(ATT, '附件05_排班约束与规则参数.xlsx'))


# ============================================================
# 生成交付物：双12周双店排班最优方案.xlsx（7个工作表）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # 预计算双店与分店汇总指标
    def store_metrics(st_filter=None):
        emps = [r for r in EMP_LEDGER if (st_filter is None or r['store'] == st_filter)]
        sts = STORE_CODES if st_filter is None else [st_filter]
        req_p = sum(DEMAND[st][d][sc][ri] for st in sts for d in range(7) for sc in SHIFT_CODES for ri in range(4))
        req_h = sum(DEMAND[st][d][sc][ri] * SHIFT_HOURS[sc]
                    for st in sts for d in range(7) for sc in SHIFT_CODES for ri in range(4))
        total_slots = 21 * len(sts)
        gap_slots = len({(st, d, sc) for (st, d, sc, _) in GAPS if st in sts})
        filled_slots = total_slots - gap_slots
        fill_p = sum(r['shift_cnt'] for r in emps)
        fill_h = sum(r['total_h'] for r in emps)
        reg_h = sum(r['reg_h'] for r in emps)
        ot_h = sum(r['ot_h'] for r in emps)
        reg_c = round(sum(r['reg_cost'] for r in emps), 2)
        ot_c = round(sum(r['ot_cost'] for r in emps), 2)
        promo_c = round(sum(r['promo_cost'] for r in emps), 2)
        tot_c = round(sum(r['total_cost'] for r in emps), 2)
        sales = round(sum(sum(STORE_MAP[st]['daily_sales']) for st in sts), 2)
        prim = sum(r['prim_cnt'] for r in emps)
        ot_emp_cnt = sum(1 for r in emps if r['ot_h'] > 0)
        return dict(
            headcount=len(emps), total_slots=total_slots, filled_slots=filled_slots,
            slot_fill_rate=round(filled_slots / total_slots * 100, 1),
            req_p=req_p, fill_p=fill_p, gap_p=req_p - fill_p,
            hc_fill_rate=round(fill_p / req_p * 100, 1),
            req_h=req_h, fill_h=fill_h, gap_h=req_h - fill_h,
            hrs_fill_rate=round(fill_h / req_h * 100, 1),
            reg_h=reg_h, ot_h=ot_h, ot_emp_cnt=ot_emp_cnt,
            ot_pct_h=round(ot_h / fill_h * 100, 2),
            reg_c=reg_c, ot_c=ot_c, promo_c=promo_c, tot_c=tot_c,
            ot_pct_c=round(ot_c / tot_c * 100, 2),
            sales=sales, labor_pct=round(tot_c / sales * 100, 2),
            prim=prim, prim_rate=round(prim / fill_p * 100, 1),
        )

    m_all = store_metrics(None)
    m_sh = store_metrics('SH-S01')
    m_cd = store_metrics('CD-S01')

    # Sheet 1: 方案总览与KPI
    ov_rows = [
        ['门店编制人数（人）', m_sh['headcount'], m_cd['headcount'], m_all['headcount'], 'FT 15 + PT 5 + TEMP 4'],
        ['店日班次槽总数（槽）', m_sh['total_slots'], m_cd['total_slots'], m_all['total_slots'], '2店×7天×3班次'],
        ['足额满足槽位数（槽）', m_sh['filled_slots'], m_cd['filled_slots'], m_all['filled_slots'], '唯一缺口：CD-S01 12-14 D班'],
        ['槽位满足率（%）', f"{m_sh['slot_fill_rate']:.1f}%", f"{m_cd['slot_fill_rate']:.1f}%", f"{m_all['slot_fill_rate']:.1f}%", '足额槽位÷总槽位'],
        ['需求总人次（人次）', m_sh['req_p'], m_cd['req_p'], m_all['req_p'], '来自附件04'],
        ['实排总人次（人次）', m_sh['fill_p'], m_cd['fill_p'], m_all['fill_p'], '缺口1人次（CD-S01 周日D ADV）'],
        ['人次满足率（%）', f"{m_sh['hc_fill_rate']:.1f}%", f"{m_cd['hc_fill_rate']:.1f}%", f"{m_all['hc_fill_rate']:.1f}%", '实排人次÷需求人次'],
        ['需求总工时（h）', m_sh['req_h'], m_cd['req_h'], m_all['req_h'], '按M=8h/D=4h/E=8h折算'],
        ['实排总工时（h）', m_sh['fill_h'], m_cd['fill_h'], m_all['fill_h'], '工时满足率99.5%'],
        ['工时满足率（%）', f"{m_sh['hrs_fill_rate']:.1f}%", f"{m_cd['hrs_fill_rate']:.1f}%", f"{m_all['hrs_fill_rate']:.1f}%", '实排工时÷需求工时'],
        ['常规工时（h）', m_sh['reg_h'], m_cd['reg_h'], m_all['reg_h'], 'FT≤40h + PT≤24h + TEMP≤40h'],
        ['加班工时（h）', m_sh['ot_h'], m_cd['ot_h'], m_all['ot_h'], f"涉及{m_all['ot_emp_cnt']}名FT（SH-E09 4h；CD-E02 4h/E03 8h/E06 8h）"],
        ['加班占比-工时口径（%）', f"{m_sh['ot_pct_h']:.2f}%", f"{m_cd['ot_pct_h']:.2f}%", f"{m_all['ot_pct_h']:.2f}%", '加班工时÷实排总工时'],
        ['常规人力成本（CNY）', m_sh['reg_c'], m_cd['reg_c'], m_all['reg_c'], '含FT 1.20福利系数'],
        ['加班人力成本（CNY）', m_sh['ot_c'], m_cd['ot_c'], m_all['ot_c'], '按基础时薪×1.50'],
        ['双12正日激励（CNY）', m_sh['promo_c'], m_cd['promo_c'], m_all['promo_c'], '12-12当日164.0h×5.00元/h'],
        ['周总人力成本（CNY）', m_sh['tot_c'], m_cd['tot_c'], m_all['tot_c'], 'MILP全局成本最优解'],
        ['加班占比-成本口径（%）', f"{m_sh['ot_pct_c']:.2f}%", f"{m_cd['ot_pct_c']:.2f}%", f"{m_all['ot_pct_c']:.2f}%", '加班成本÷周总人力成本'],
        ['双12周预估销售额（CNY）', m_sh['sales'], m_cd['sales'], m_all['sales'], '来自附件01分日预测'],
        ['综合Labor%（%）', f"{m_sh['labor_pct']:.2f}%", f"{m_cd['labor_pct']:.2f}%", f"{m_all['labor_pct']:.2f}%", '管控目标6.0%~8.0%内达标'],
        ['主岗匹配率（%）', f"{m_sh['prim_rate']:.1f}%", f"{m_cd['prim_rate']:.1f}%", f"{m_all['prim_rate']:.1f}%", f"{m_all['prim']}/{m_all['fill_p']}班次担任主岗"],
        ['L1~L8硬规则违规数', 0, 0, 0, '100%合规（0违约）'],
    ]
    write_table(wb, '方案总览与KPI', f'{BRAND} 双12大促周（{PERIOD}）排班最优方案核心KPI总览',
                ['指标项', '上海旗舰店(SH-S01)', '成都旗舰店(CD-S01)', '双店合计', '口径与审计说明'],
                ov_rows, [26, 20, 20, 18, 48])

    # Sheet 2: 分店分日班次排班矩阵
    mat_rows = []
    for ei, e in enumerate(EMPLOYEES):
        r = EMP_LEDGER[ei]
        day_cells = []
        for d in range(7):
            if (ei, d) in ASSIGNMENTS:
                sc, rc = ASSIGNMENTS[(ei, d)]
                day_cells.append(f'{sc}({rc})')
            elif e['leaves'] and any(lv[1] == d for lv in e['leaves']):
                lv = next(lv for lv in e['leaves'] if lv[1] == d)
                day_cells.append(f'休({lv[2]})')
            elif e['etype'] == 'TEMP' and e['unavail'].get(d) == 'ALL':
                day_cells.append('未驻店')
            else:
                day_cells.append('休')
        mat_rows.append([
            e['store'], e['id'], e['name'], e['title'], e['etype'], e['roles'][0],
            *day_cells,
            r['shift_cnt'], r['total_h'], r['reg_h'], r['ot_h'],
            r['promo_h'], f"{r['prim_cnt']}/{r['shift_cnt']}", r['total_cost'],
        ])
    write_table(wb, '分店分日班次排班矩阵', '24名员工 × 7天（2025-12-08~12-14）班次与岗位分配矩阵',
                ['门店', '员工ID', '姓名', '职务', '用工', '主岗'] +
                [f'{dt[-5:]}({wk})' for dt, wk, _, _ in DAYS] +
                ['周班次', '总工时h', '常规h', '加班h', '12-12h', '主岗匹配', '周成本CNY'],
                mat_rows, [9, 9, 9, 18, 7, 7] + [11] * 7 + [8, 9, 8, 8, 8, 9, 12])

    # Sheet 3: 42槽位需求满足与缺口表
    slot_audit_rows = []
    slot_no = 1
    for st in STORE_CODES:
        for d in range(7):
            dt, wk, _, _ = DAYS[d]
            for sc in SHIFT_CODES:
                req = DEMAND[st][d][sc]
                actual = [0, 0, 0, 0]
                names_by_role = {rc: [] for rc in ROLE_CODES}
                for ei, e in enumerate(EMPLOYEES):
                    if e['store'] == st and (ei, d) in ASSIGNMENTS:
                        asc, arc = ASSIGNMENTS[(ei, d)]
                        if asc == sc:
                            actual[ROLE_CODES.index(arc)] += 1
                            names_by_role[arc].append(f"{e['name']}({e['id']})")
                req_tot = sum(req)
                act_tot = sum(actual)
                gap_tot = req_tot - act_tot
                gap_desc = []
                for ri, rc in enumerate(ROLE_CODES):
                    if actual[ri] < req[ri]:
                        gap_desc.append(f'{rc}缺{req[ri]-actual[ri]}人')
                roster_txt = '；'.join(
                    f"{rc}:{'、'.join(names_by_role[rc])}"
                    for rc in ROLE_CODES if names_by_role[rc]
                )
                status = '足额满足' if gap_tot == 0 else f'存在缺口（{"，".join(gap_desc)}）'
                slot_audit_rows.append([
                    f'S{slot_no:02d}', st, dt, wk, sc, SHIFT_HOURS[sc],
                    f'{req[0]}/{req[1]}/{req[2]}/{req[3]}',
                    f'{actual[0]}/{actual[1]}/{actual[2]}/{actual[3]}',
                    req_tot, act_tot, gap_tot,
                    req_tot * SHIFT_HOURS[sc], act_tot * SHIFT_HOURS[sc],
                    status, roster_txt,
                ])
                slot_no += 1
    write_table(wb, '42槽位需求满足与缺口表', '双店42个店日班次槽（SM/ADV/POS/OPS）逐槽需求满足审计表',
                ['槽位', '门店', '日期', '星期', '班次', '时长h', '需求(SM/ADV/POS/OPS)',
                 '实排(SM/ADV/POS/OPS)', '需求人次', '实排人次', '缺口人次',
                 '需求工时h', '实排工时h', '槽位状态', '实排人员与岗位名单'],
                slot_audit_rows, [7, 9, 12, 7, 7, 8, 20, 20, 10, 10, 10, 10, 10, 24, 58])

    # Sheet 4: 逐人逐日班次明细与成本核算
    det_rows = [[
        r['store'], r['date'], r['weekday'], r['shift'], r['shift_name'], r['window'],
        r['emp_id'], r['name'], r['etype'], r['primary_role'], r['assigned_role'], r['is_primary'],
        r['hours'], r['is_promo_day'], r['cum_hours'], r['day_reg_h'], r['day_ot_h'],
        r['reg_cost'], r['ot_cost'], r['promo_cost'], r['total_cost'],
    ] for r in SHIFT_RECORDS]
    write_table(wb, '逐人逐日班次明细与成本核算', f'全周{len(SHIFT_RECORDS)}班次逐单排班与CNY成本核算明细',
                ['门店', '日期', '星期', '班次', '班次名', '时段', '员工ID', '姓名', '用工',
                 '主岗', '实任岗位', '是否主岗', '计薪工时h', '12-12正日', '周累计工时h',
                 '当班常规h', '当班加班h', '常规薪酬CNY', '加班薪酬CNY', '正日激励CNY', '当班总成本CNY'],
                det_rows, [9, 12, 7, 7, 8, 13, 9, 9, 7, 7, 9, 9, 10, 10, 12, 10, 10, 12, 12, 12, 14])

    # Sheet 5: 分店分日工时成本与Labor%
    dd_rows = []
    for st in STORE_CODES:
        for d in range(7):
            dt, wk, tag, _ = DAYS[d]
            dc = DAILY_COST[(st, d)]
            sal = STORE_MAP[st]['daily_sales'][d]
            lp = round(dc['total_cost'] / sal * 100, 2)
            dd_rows.append([st, STORE_MAP[st]['name'], dt, wk, tag,
                            dc['headcount'], dc['hours'], dc['ot_hours'],
                            dc['reg_cost'], dc['ot_cost'], dc['promo_cost'], dc['total_cost'],
                            sal, f'{lp:.2f}%'])
        st_m = m_sh if st == 'SH-S01' else m_cd
        dd_rows.append([st, STORE_MAP[st]['name'], '门店周小计', '7天', '-',
                        st_m['fill_p'], st_m['fill_h'], st_m['ot_h'],
                        st_m['reg_c'], st_m['ot_c'], st_m['promo_c'], st_m['tot_c'],
                        st_m['sales'], f"{st_m['labor_pct']:.2f}%"])
    dd_rows.append(['ALL', '双店合计', PERIOD, '7天', '双12大促周',
                    m_all['fill_p'], m_all['fill_h'], m_all['ot_h'],
                    m_all['reg_c'], m_all['ot_c'], m_all['promo_c'], m_all['tot_c'],
                    m_all['sales'], f"{m_all['labor_pct']:.2f}%"])
    write_table(wb, '分店分日工时成本与Labor%', '分门店分日实排工时、加班成本归集与预估Labor%核对表',
                ['门店', '门店名称', '日期', '星期', '大促阶段', '实排人次', '实排工时h', '当日加班h',
                 '常规成本CNY', '加班成本CNY', '正日激励CNY', '当日总成本CNY', '预估销售额CNY', '当日Labor%'],
                dd_rows, [9, 13, 16, 7, 12, 10, 10, 10, 12, 12, 12, 14, 14, 11])

    # Sheet 6: 劳动规则L1至L8合规审计
    aud_rows = []
    for ei, e in enumerate(EMPLOYEES):
        r = EMP_LEDGER[ei]
        l4_ok = (32.0 <= r['total_h'] <= 48.0) if e['etype'] == 'FT' else '不适用'
        l5_ok = (r['total_h'] <= 24.0 and r['ot_h'] == 0) if e['etype'] == 'PT' else '不适用'
        l6_ok = (r['total_h'] <= 40.0 and r['ot_h'] == 0) if e['etype'] == 'TEMP' else '不适用'
        aud_rows.append([
            e['store'], e['id'], e['name'], e['etype'],
            'PASS(≤1)', f"PASS(最小间隔{r['min_gap_h']:.1f}h≥11h)",
            f"PASS(连班{r['max_consec']}天≤6天)",
            f"PASS({r['total_h']:.1f}h)" if l4_ok is True else l4_ok,
            f"PASS({r['total_h']:.1f}h≤24h)" if l5_ok is True else l5_ok,
            f"PASS({r['total_h']:.1f}h≤40h)" if l6_ok is True else l6_ok,
            'PASS(0冲突)', 'PASS(100%资质命中)', '全部合规(0违规)'
        ])
    write_table(wb, '劳动规则L1至L8合规审计', '24名员工劳动规则L1~L8逐人合规审计台账（0违规）',
                ['门店', '员工ID', '姓名', '用工', 'L1单日单班', 'L2间隔≥11h', 'L3连班≤6天',
                 'L4全职[32,48]h', 'L5兼职≤24h', 'L6临促≤40h', 'L7请假可用时段', 'L8技能资质', '总结论'],
                aud_rows, [9, 9, 9, 8, 11, 18, 16, 16, 16, 16, 14, 16, 14])

    # Sheet 7: 缺口根因与调度优化建议
    adv_rows = [
        ['唯一缺口槽位锁定', 'CD-S01 2025-12-14(周日) D班（14:00-18:00）缺 1 名母婴顾问（ADV）',
         '当日CD-S01需要 M班SM=1、E班SM=1、D班ADV=2，合计4个{SM,ADV}刚性/需求席位；但具备SM/ADV资质的CD-E04已批年假、兼职CD-E07周日家庭日不可用、临促CD-E09/E10无ADV资质，仅剩CD-E01/E02/E03共3人，受L1单日单班硬约束最多覆盖3席，故必然存在1名ADV缺口。',
         '优先建议：沟通CD-E07(兼职母婴顾问)调剂周日14:00-18:00出勤（仅增加4h×26=104元成本，即可将CD-S01槽位满足率提至100%，全双12周达42/42满槽！）；备选：协商CD-E04将年假顺延至周一平峰期。'],
        ['高薪低配与加班结构控制', f"全周总加班仅{m_all['ot_h']:.1f}h（占总工时{m_all['ot_pct_h']:.2f}%、总成本{m_all['ot_pct_c']:.2f}%）",
         '通过把高时薪店长（SH-E01 72元/h）严格控制在FT下限32h、让SH-E02/E03承担更多常规SM班次，并优先启用PT（24~27元/h）与TEMP（29~31元/h），上海店仅需SH-E09（最便宜FT，加班时薪43.5元/h）在周四D班加班4h即可100%满槽；成都店加班集中在低基础时薪FT（CD-E06 8h、CD-E03 8h）与周日D班救火的CD-E02（4h）。',
         '维持当前成本结构，仅在双12前一周补充1名成都周末兼职ADV即可实现双店100%满槽且无需增加FT加班。'],
        ['主岗匹配与现场体验保障', f"主岗匹配率 {m_all['prim']}/{m_all['fill_p']} = {m_all['prim_rate']:.1f}%",
         '上海店主岗匹配率达94.1%（仅4个高峰D/E班由多能工顺位跨岗），成都店达86.0%（主要因周四/周五副店长请假与高峰值班经理轮转调配）。',
         '对偶发跨岗的CD-E03（母婴顾问兼任SM）、CD-E04（周四顶岗POS）提前完成交接点检即可。'],
    ]
    write_table(wb, '缺口根因与调度优化建议', '唯一缺口数学/业务根因剖析与可落地调度优化建议',
                ['分析维度', '核心结论', '数据与规则根因', '可落地优化建议'],
                adv_rows, [22, 34, 62, 62])

    wb.save(os.path.join(DEL, '双12周双店排班最优方案.xlsx'))
    return m_all, m_sh, m_cd


def build_stats(m_all, m_sh, m_cd):
    emp_summary = {}
    for r in EMP_LEDGER:
        emp_summary[r['id']] = dict(
            name=r['name'], store=r['store'], etype=r['etype'],
            primary_role=r['primary_role'], base_rate=r['base'], reg_rate=r['reg_rate'],
            ot_rate=r['ot_rate'], shifts=r['shift_cnt'], total_hours=r['total_h'],
            reg_hours=r['reg_h'], ot_hours=r['ot_h'], promo_hours=r['promo_h'],
            reg_cost=r['reg_cost'], ot_cost=r['ot_cost'], promo_cost=r['promo_cost'],
            total_cost=r['total_cost'], max_consec=r['max_consec'],
        )
    gap_list = [
        dict(store=st, date=DAY_DATES[d], weekday=DAYS[d][1], shift=sc, role=rc, short=gv)
        for (st, d, sc, rc), gv in sorted(GAPS.items())
    ]
    return dict(
        tid=TID,
        brand=BRAND,
        scenario='棉朵BloomBaby国内2直营旗舰店双12大促周排班最优方案生成',
        period=PERIOD,
        currency='CNY',
        stores={'SH-S01': '上海旗舰店', 'CD-S01': '成都旗舰店'},
        total_employees=len(EMPLOYEES),
        total_slots=42,
        total_shift_records=len(SHIFT_RECORDS),
        pure_milp_optimal_objective=PURE_OPT_OBJ,
        overall=m_all,
        store_breakdown={'SH-S01': m_sh, 'CD-S01': m_cd},
        ot_employees=[r['id'] for r in EMP_LEDGER if r['ot_h'] > 0],
        gaps=gap_list,
        rule_violations=0,
        employees=emp_summary,
    )


def main():
    generate_attachments()
    m_all, m_sh, m_cd = generate_deliverable()
    stats = build_stats(m_all, m_sh, m_cd)
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', sp)
    print('ALL:', json.dumps(m_all, ensure_ascii=False))
    print('SH:', json.dumps(m_sh, ensure_ascii=False))
    print('CD:', json.dumps(m_cd, ensure_ascii=False))
    print('GAPS:', json.dumps(stats['gaps'], ensure_ascii=False))


if __name__ == '__main__':
    main()
