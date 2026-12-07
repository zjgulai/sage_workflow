#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037541705666323 计算门店岗位需求（P2 meta_hit=false）
场景：棉朵BloomBaby 北美3合作店（LA-P01 洛杉矶 / NY-P01 纽约 / SEA-P01 西雅图）
2025-12-01~12-07（Cyber Week 后退换货潮 + 圣诞礼盒季，USD 口径）多任务工时动因岗位需求测算：
- 四项任务工时动因：销售接待(POS-SA)、礼品定制包装(POS-GP)、退换货售后质检(POS-RQ)、BOPIS自提拣货(POS-BP)
- 早(09:00-13:00)/中(13:00-17:00)/晚(17:00-21:00)三班次人次转换（4.0h付费班次，87.5%有效工时率=3.50h有效工时）
- REQ-03 开闭店安全底线（POS-SA>=1）+ REQ-04 零星兼岗归并(<0.25 FTE并入SA)与0.25进位取整
- REQ-06/07 SPLH（每工时净销售额）与 Labor%（人工成本率）核算与预警 + 策略A/B优化重算
与 T7（国内2直营店双12周、CNY、客流排队驱动）完全区分。
产出：5份 attachments/*.xlsx + 1份 deliverables/*.xlsx（6个Sheet）+ tmp/stats.json
"""
import json
import math
import os
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037541705666323'
PERIOD = '2025-12-01~2025-12-07'
FX_USD_CNY = 7.10

DAYS = [
    ('2025-12-01', '周一'),
    ('2025-12-02', '周二'),
    ('2025-12-03', '周三'),
    ('2025-12-04', '周四'),
    ('2025-12-05', '周五'),
    ('2025-12-06', '周六'),
    ('2025-12-07', '周日'),
]
SHIFTS = [
    ('早班', '09:00-13:00', 4.0),
    ('中班', '13:00-17:00', 4.0),
    ('晚班', '17:00-21:00', 4.0),
]

EFF_RATE = 0.875          # 有效工时利用率：4.0h 付费班次含 0.5h 带薪休息与交接，提供 3.50h 有效作业
SHIFT_PAID_HRS = 4.0
EFF_HRS_PER_HC = SHIFT_PAID_HRS * EFF_RATE  # 3.50h
MERGE_THRESHOLD = 0.25    # 0 < 理论人次 < 0.25 归并至同店同班次 POS-SA；>=0.25 独立设岗
ROUND_THRESHOLD = 0.25    # 小数 >= 0.25 向上取整，否则向下取整

ROLES = ['POS-SA', 'POS-GP', 'POS-RQ', 'POS-BP']
ROLE_META = {
    'POS-SA': {'name': '门店导购顾问', 'driver': 'M1_销售接待与大件咨询', 'min_hc': 1},
    'POS-GP': {'name': '礼盒包装专员', 'driver': 'M2_圣诞礼品定制包装', 'min_hc': 0},
    'POS-RQ': {'name': '售后质检专员', 'driver': 'M3_CyberWeek退换货质检', 'min_hc': 0},
    'POS-BP': {'name': 'BOPIS拣货专员', 'driver': 'M4_到店自提拣货核销', 'min_hc': 0},
}

# 标准工时动因（分钟/单位）
STD_MIN = {
    'footfall': 1.8,        # 进店客流基础迎宾/指引/巡检
    'reg_order': 4.5,       # 常规成交收银结账
    'big_demo': 22.0,       # 大件(婴儿车/安全座椅)体验试推与讲解
    'gift_std': 8.0,        # 标准圣诞礼盒封装
    'gift_custom': 14.0,    # 定制刺绣贺卡礼盒
    'gift_big': 18.0,       # 大件礼盒防护包装
    'ret_std': 9.0,         # 常规完好退换（未拆封核验入库）
    'ret_open': 16.0,       # 拆封待复检（配件清点/消杀重装评估）
    'ret_safety': 24.0,     # 高敏安全件（疑似瑕疵/批次核验/隔离报废留证）
    'bopis_single': 6.0,    # 单件快提自提
    'bopis_multi': 11.0,    # 多件复合自提
    'bopis_big': 16.0,      # 大件库位自提助搬
}

STORES = {
    'LA-P01': {
        'name': '棉朵洛杉矶圣莫尼卡合作店',
        'city': 'Los Angeles, CA',
        'tz': 'PST (UTC-8)',
        'open_hours': '09:00-21:00 (12h)',
        'area_sqft': 2800,
        'profile': '圣诞礼盒送礼+婴儿车/安全座椅大件体验主力合作店',
        'burden': 0.180,
        'wages': {'POS-SA': 21.00, 'POS-GP': 20.00, 'POS-RQ': 23.00, 'POS-BP': 21.50},
        'splh_min': 145.00,
        'labor_max': 0.195,
    },
    'NY-P01': {
        'name': '棉朵纽约曼哈顿SOHO合作店',
        'city': 'New York, NY',
        'tz': 'EST (UTC-5)',
        'open_hours': '09:00-21:00 (12h)',
        'area_sqft': 2200,
        'profile': '高时薪高线上渗透门店：BORIS网购退换+BOPIS自提压力居3店之首',
        'burden': 0.190,
        'wages': {'POS-SA': 23.50, 'POS-GP': 22.00, 'POS-RQ': 25.00, 'POS-BP': 23.00},
        'splh_min': 165.00,
        'labor_max': 0.200,
    },
    'SEA-P01': {
        'name': '棉朵西雅图贝尔维尤合作店',
        'city': 'Bellevue / Seattle, WA',
        'tz': 'PST (UTC-8)',
        'open_hours': '09:00-21:00 (12h)',
        'area_sqft': 2100,
        'profile': '社区亲子稳健店：早班存在低频零星礼盒需求，周中退换平缓、周末稳步冲高',
        'burden': 0.175,
        'wages': {'POS-SA': 22.00, 'POS-GP': 20.00, 'POS-RQ': 24.00, 'POS-BP': 22.00},
        'splh_min': 140.00,
        'labor_max': 0.190,
    },
}

# ============================================================
# 确定性原始运营数据生成参数（写入附件02/03/04作为真实底层输入）
# 各班次业务量严格体现 Cyber Week 后退换潮（周一至周三偏高）+ 圣诞礼盒季（周中爬坡、周末爆发）
# ============================================================
# 日度基准缩放与结构特征：(gross_base, foot_mult, ret_wave, gift_wave, bopis_wave)
DAY_PROFILE = {
    '2025-12-01': dict(sales=0.78, foot=0.78, ret=1.45, gift=0.75, bopis=1.35),  # Cyber Monday 退换+自提潮起
    '2025-12-02': dict(sales=0.82, foot=0.80, ret=1.40, gift=0.85, bopis=1.25),  # 周二退换高峰持续
    '2025-12-03': dict(sales=0.88, foot=0.85, ret=1.18, gift=0.95, bopis=1.08),  # 周三退换趋缓、礼盒起量
    '2025-12-04': dict(sales=0.96, foot=0.92, ret=0.98, gift=1.08, bopis=1.00),  # 周四圣诞采购升温
    '2025-12-05': dict(sales=1.12, foot=1.10, ret=0.90, gift=1.25, bopis=1.05),  # 周五下班礼盒采购放量
    '2025-12-06': dict(sales=1.48, foot=1.45, ret=1.15, gift=1.68, bopis=1.32),  # 周六全店爆发（采购+周末退换交汇）
    '2025-12-07': dict(sales=1.36, foot=1.34, ret=1.06, gift=1.54, bopis=1.20),  # 周日家庭亲子全天高客流
}

# 门店日基准与班次分布权重
STORE_BASE = {
    'LA-P01': dict(
        day_gross=11600.0, day_foot=250, reg_rate=0.33, demo_rate=0.048,
        day_gift=34, gift_mix=(0.52, 0.30, 0.18),
        day_ret=18, boris_share=0.58, ret_mix=(0.55, 0.32, 0.13), avg_ret_usd=78.0,
        day_bopis=24, bopis_mix=(0.50, 0.34, 0.16),
        shift_w={'早班': (0.24, 0.20, 0.22, 0.24),   # (sales/foot, gift, ret, bopis)
                 '中班': (0.43, 0.44, 0.45, 0.44),
                 '晚班': (0.33, 0.36, 0.33, 0.32)},
    ),
    'NY-P01': dict(
        day_gross=9400.0, day_foot=215, reg_rate=0.30, demo_rate=0.038,
        day_gift=26, gift_mix=(0.48, 0.38, 0.14),
        day_ret=27, boris_share=0.72, ret_mix=(0.46, 0.36, 0.18), avg_ret_usd=84.0,
        day_bopis=33, bopis_mix=(0.45, 0.38, 0.17),
        shift_w={'早班': (0.23, 0.19, 0.25, 0.26),
                 '中班': (0.44, 0.45, 0.44, 0.43),
                 '晚班': (0.33, 0.36, 0.31, 0.31)},
    ),
    'SEA-P01': dict(
        day_gross=7800.0, day_foot=175, reg_rate=0.32, demo_rate=0.042,
        day_gift=20, gift_mix=(0.56, 0.29, 0.15),
        day_ret=13, boris_share=0.54, ret_mix=(0.58, 0.30, 0.12), avg_ret_usd=72.0,
        day_bopis=17, bopis_mix=(0.55, 0.32, 0.13),
        shift_w={'早班': (0.22, 0.15, 0.21, 0.22),
                 '中班': (0.44, 0.47, 0.45, 0.46),
                 '晚班': (0.34, 0.38, 0.34, 0.32)},
    ),
}


def split_int(total, weights):
    """按权重将整数精确拆分，余数按最大小数部分分配，严格保证合计=total。"""
    raw = [total * w for w in weights]
    floored = [int(math.floor(x)) for x in raw]
    rem = total - sum(floored)
    order = sorted(range(len(weights)), key=lambda i: -(raw[i] - floored[i]))
    for idx in order[:rem]:
        floored[idx] += 1
    return floored


def build_raw_records():
    """构建 63 条最细粒度门店×日期×班次原始业务流水（输入真相源）。"""
    records = []
    for s_idx, sid in enumerate(['LA-P01', 'NY-P01', 'SEA-P01']):
        sb = STORE_BASE[sid]
        for d_idx, (dt, wk) in enumerate(DAYS):
            dp = DAY_PROFILE[dt]
            # 生成日总量（含确定性微扰动保持真实零售波动）
            jitter = 1.0 + ((s_idx * 7 + d_idx * 3) % 5 - 2) * 0.015
            day_foot = round(sb['day_foot'] * dp['foot'] * jitter)
            day_reg = round(day_foot * sb['reg_rate'])
            day_demo = max(2, round(day_foot * sb['demo_rate']))
            day_gross = round(sb['day_gross'] * dp['sales'] * jitter, 2)

            day_gift = round(sb['day_gift'] * dp['gift'])
            day_ret = round(sb['day_ret'] * dp['ret'])
            day_bopis = round(sb['day_bopis'] * dp['bopis'])

            # 构造真实边界案例：
            # 1) SEA-P01 周一/周二早班礼盒量仅 2 单 -> 触发 REQ-04 (<0.25 FTE 兼岗归并至 POS-SA)
            # 2) SEA-P01 周三早班礼盒=0，周日早班高敏安全退换件=0
            # 3) NY-P01 周一~周三 BORIS 退换潮 + BOPIS 高压导致净销售下滑且 Labor% 预警

            # 分班次精确分配
            w_sf = [sb['shift_w'][sh[0]][0] for sh in SHIFTS]
            w_gf = [sb['shift_w'][sh[0]][1] for sh in SHIFTS]
            w_rt = [sb['shift_w'][sh[0]][2] for sh in SHIFTS]
            w_bp = [sb['shift_w'][sh[0]][3] for sh in SHIFTS]

            sh_foot = split_int(day_foot, w_sf)
            sh_reg = split_int(day_reg, w_sf)
            sh_demo = split_int(day_demo, w_sf)
            sh_gift = split_int(day_gift, w_gf)
            sh_ret = split_int(day_ret, w_rt)
            sh_bopis = split_int(day_bopis, w_bp)

            # 显式注入 SEA-P01 周一/周二早班低频礼盒边界（1-2单 < 0.25 FTE）以覆盖 REQ-04 兼岗规则
            if sid == 'SEA-P01' and dt in ('2025-12-01', '2025-12-02'):
                diff = sh_gift[0] - 2
                sh_gift[0] = 2
                sh_gift[1] += diff
            # 显式构造 1 个 0 礼盒需求早班（SEA-P01 周三早班礼盒=0，集中至中班）或 0 退换边界
            if sid == 'SEA-P01' and dt == '2025-12-03':
                sh_gift[1] += sh_gift[0]
                sh_gift[0] = 0

            # 分配毛销售额到班次，使合计严格等于 day_gross
            sh_gross = []
            acc_g = 0.0
            for i in range(3):
                if i < 2:
                    g = round(day_gross * w_sf[i], 2)
                    sh_gross.append(g)
                    acc_g += g
                else:
                    sh_gross.append(round(day_gross - acc_g, 2))

            for i, (sh_name, sh_span, sh_hrs) in enumerate(SHIFTS):
                # 礼盒拆三级
                g_cnt = sh_gift[i]
                g_std, g_cust, g_big = split_int(g_cnt, sb['gift_mix'])
                if sid == 'SEA-P01' and dt in ('2025-12-01', '2025-12-02') and i == 0:
                    g_std, g_cust, g_big = 2, 0, 0

                # 退换拆三级 + BORIS 数
                r_cnt = sh_ret[i]
                r_std, r_open, r_safe = split_int(r_cnt, sb['ret_mix'])
                if sid == 'SEA-P01' and dt == '2025-12-07' and i == 0:
                    # 周日早班无高敏安全件
                    r_std += r_safe
                    r_safe = 0
                boris_cnt = round(r_cnt * sb['boris_share'])
                ret_deduct = round(r_cnt * sb['avg_ret_usd'] * (1.0 + 0.04 * ((i + d_idx) % 3 - 1)), 2)
                net_sales = round(sh_gross[i] - ret_deduct, 2)

                # BOPIS 拆三级
                b_cnt = sh_bopis[i]
                b_s, b_m, b_b = split_int(b_cnt, sb['bopis_mix'])

                records.append(dict(
                    store=sid, date=dt, weekday=wk, shift=sh_name, span=sh_span, shift_hrs=sh_hrs,
                    footfall=sh_foot[i], reg_orders=sh_reg[i], big_demos=sh_demo[i],
                    gross_sales=sh_gross[i], ret_deduction=ret_deduct, net_sales=net_sales,
                    gift_std=g_std, gift_custom=g_cust, gift_big=g_big, gift_total=g_cnt,
                    ret_std=r_std, ret_open=r_open, ret_safety=r_safe, ret_total=r_cnt, boris_cnt=boris_cnt,
                    bopis_single=b_s, bopis_multi=b_m, bopis_big=b_b, bopis_total=b_cnt,
                ))

    # 确定性离散边界清理：微调单个基础计数(+1)使任何岗位FTE（无论精确浮点或2位小数纯工时除法）均远离0.25阈值灰区
    def _near_edge(h):
        if h == 0:
            return False
        for val in (h / EFF_HRS_PER_HC, round(h, 2) / EFF_HRS_PER_HC):
            if abs((val - math.floor(val)) - ROUND_THRESHOLD) < 0.03:
                return True
        return False

    for r in records:
        for _ in range(10):
            h_gp = (r['gift_std'] * STD_MIN['gift_std'] + r['gift_custom'] * STD_MIN['gift_custom'] + r['gift_big'] * STD_MIN['gift_big']) / 60.0
            if not _near_edge(h_gp):
                break
            if h_gp / EFF_HRS_PER_HC < 0.25 and r['gift_std'] > 0:
                r['gift_std'] -= 1
                r['gift_total'] -= 1
            else:
                r['gift_std'] += 1
                r['gift_total'] += 1
        for _ in range(10):
            h_rq = (r['ret_std'] * STD_MIN['ret_std'] + r['ret_open'] * STD_MIN['ret_open'] + r['ret_safety'] * STD_MIN['ret_safety']) / 60.0
            if not _near_edge(h_rq):
                break
            r['ret_std'] += 1
            r['ret_total'] += 1
        for _ in range(10):
            h_bp = (r['bopis_single'] * STD_MIN['bopis_single'] + r['bopis_multi'] * STD_MIN['bopis_multi'] + r['bopis_big'] * STD_MIN['bopis_big']) / 60.0
            if not _near_edge(h_bp):
                break
            r['bopis_single'] += 1
            r['bopis_total'] += 1
        # 计算归并后再检查 POS-SA
        for _ in range(20):
            h_gp = (r['gift_std'] * STD_MIN['gift_std'] + r['gift_custom'] * STD_MIN['gift_custom'] + r['gift_big'] * STD_MIN['gift_big']) / 60.0
            h_rq = (r['ret_std'] * STD_MIN['ret_std'] + r['ret_open'] * STD_MIN['ret_open'] + r['ret_safety'] * STD_MIN['ret_safety']) / 60.0
            h_bp = (r['bopis_single'] * STD_MIN['bopis_single'] + r['bopis_multi'] * STD_MIN['bopis_multi'] + r['bopis_big'] * STD_MIN['bopis_big']) / 60.0
            merged = sum(h for h in (h_gp, h_rq, h_bp) if 0 < h / EFF_HRS_PER_HC < MERGE_THRESHOLD)
            h_sa = (r['footfall'] * STD_MIN['footfall'] + r['reg_orders'] * STD_MIN['reg_order'] + r['big_demos'] * STD_MIN['big_demo']) / 60.0 + merged
            if not _near_edge(h_sa):
                break
            r['footfall'] += 3
    return records


def threshold_round(x, th=ROUND_THRESHOLD):
    base = math.floor(x)
    frac = x - base
    return base + (1 if frac >= th else 0)


def compute_shift_demand(rec):
    """严格按 REQ-01~06 计算单个班次的工时、人次、成本与人效指标。"""
    st = STORES[rec['store']]
    # M1~M4 纯作业工时（小时）
    h_sa_pure = (rec['footfall'] * STD_MIN['footfall']
                 + rec['reg_orders'] * STD_MIN['reg_order']
                 + rec['big_demos'] * STD_MIN['big_demo']) / 60.0
    h_gp_pure = (rec['gift_std'] * STD_MIN['gift_std']
                 + rec['gift_custom'] * STD_MIN['gift_custom']
                 + rec['gift_big'] * STD_MIN['gift_big']) / 60.0
    h_rq_pure = (rec['ret_std'] * STD_MIN['ret_std']
                 + rec['ret_open'] * STD_MIN['ret_open']
                 + rec['ret_safety'] * STD_MIN['ret_safety']) / 60.0
    h_bp_pure = (rec['bopis_single'] * STD_MIN['bopis_single']
                 + rec['bopis_multi'] * STD_MIN['bopis_multi']
                 + rec['bopis_big'] * STD_MIN['bopis_big']) / 60.0

    pure_map = {'POS-SA': h_sa_pure, 'POS-GP': h_gp_pure, 'POS-RQ': h_rq_pure, 'POS-BP': h_bp_pure}
    raw_fte = {r: pure_map[r] / EFF_HRS_PER_HC for r in ROLES}

    # REQ-04: 非底线专岗 0 < raw_fte < 0.25 并入 POS-SA
    merged_from = {}
    adj_pure = {'POS-SA': h_sa_pure}
    hc = {}
    rule_tags = []

    for r in ['POS-GP', 'POS-RQ', 'POS-BP']:
        if 0 < raw_fte[r] < MERGE_THRESHOLD:
            merged_from[r] = pure_map[r]
            adj_pure[r] = 0.0
            hc[r] = 0
            rule_tags.append(f'REQ-04归并({r}->{round(pure_map[r],2)}h并入SA)')
        elif pure_map[r] == 0:
            adj_pure[r] = 0.0
            hc[r] = 0
            rule_tags.append(f'{r}零需求')
        else:
            adj_pure[r] = pure_map[r]
            hc[r] = threshold_round(raw_fte[r])

    merged_total = sum(merged_from.values())
    adj_pure['POS-SA'] = h_sa_pure + merged_total
    adj_fte = {r: adj_pure[r] / EFF_HRS_PER_HC for r in ROLES}
    sa_rounded = threshold_round(adj_fte['POS-SA'])
    if sa_rounded < 1:
        hc['POS-SA'] = 1
        rule_tags.append('REQ-03安全保底(SA->1)')
    else:
        hc['POS-SA'] = sa_rounded

    # 断言检验：所有用于取整判定决策的 FTE 小数部分不得落在 [0.22, 0.28] 模糊灰区
    for r in ROLES:
        val = adj_fte[r] if r == 'POS-SA' else raw_fte[r]
        if val > 0:
            frac = val - math.floor(val)
            assert abs(frac - ROUND_THRESHOLD) >= 0.025, (
                f"Ambiguous threshold boundary: {rec['store']} {rec['date']} {rec['shift']} {r} fte={val:.4f}"
            )

    total_pure = sum(pure_map.values())
    total_pure_adj = sum(adj_pure.values())
    assert abs(total_pure - total_pure_adj) < 1e-9, '工时归并守恒校验失败'

    buffered_hrs = total_pure / EFF_RATE
    total_hc = sum(hc.values())
    paid_hrs = total_hc * SHIFT_PAID_HRS

    # REQ-05 人工成本（逐岗：排班付费工时 × 基础时薪 × (1+附加税率)）
    role_cost = {}
    for r in ROLES:
        loaded_rate = st['wages'][r] * (1.0 + st['burden'])
        role_cost[r] = round(hc[r] * SHIFT_PAID_HRS * loaded_rate, 2)
    labor_cost = round(sum(role_cost.values()), 2)

    splh = rec['net_sales'] / paid_hrs if paid_hrs > 0 else 0.0
    labor_pct = labor_cost / rec['net_sales'] if rec['net_sales'] > 0 else 0.0
    utilization = buffered_hrs / paid_hrs if paid_hrs > 0 else 0.0
    role_sat = {r: (adj_fte[r] / hc[r] if hc[r] > 0 else 0.0) for r in ROLES}
    overload_roles = [r for r in ROLES if role_sat[r] > 1.08]

    eff_alerts = []
    if splh < st['splh_min']:
        eff_alerts.append(f'SPLH<{st["splh_min"]:.0f}')
    if labor_pct > st['labor_max']:
        eff_alerts.append(f'Labor%>{st["labor_max"]*100:.1f}%')
    alert_reasons = list(eff_alerts)
    if overload_roles:
        alert_reasons.append('单岗高负荷>108%(' + '/'.join(f'{r}:{role_sat[r]*100:.0f}%' for r in overload_roles) + ')')

    return dict(
        pure=pure_map,
        raw_fte=raw_fte,
        merged_from=merged_from,
        merged_total=merged_total,
        adj_pure=adj_pure,
        adj_fte=adj_fte,
        hc=hc,
        total_hc=total_hc,
        total_pure=total_pure,
        buffered_hrs=buffered_hrs,
        paid_hrs=paid_hrs,
        role_cost=role_cost,
        labor_cost=labor_cost,
        splh=splh,
        labor_pct=labor_pct,
        utilization=utilization,
        role_sat=role_sat,
        overload_roles=overload_roles,
        eff_alerts=eff_alerts,
        rule_tags=rule_tags,
        alert_reasons=alert_reasons,
    )


def build_sample_returns():
    """生成附件04 Sheet2 的 36 条代表性 Cyber Week 异常/BORIS退换货抽样明细。"""
    samples = []
    skus = [
        ('BB-1000', '轻便婴儿车', '高敏安全件', '客户反馈折叠卡扣偏紧，按安全规范隔离复检并留证'),
        ('CS-200', '提篮式安全座椅', '高敏安全件', 'ISOFix 底座锁扣异响检测，禁止直接二次上架'),
        ('MB-300', '新生儿提篮', '拆封待复检', '外箱拆封且内衬轻微压痕，消杀评估后降级处理'),
        ('BF-150', '防胀气玻璃奶瓶', '拆封待复检', '母婴入口品已拆塑封，按卫生规范不二次上架转报废'),
        ('FM-02', '智能辅食机', '拆封待复检', '水箱试水痕迹需烘干消毒+配件清点'),
        ('BS-4', '有机棉四件套', '常规完好退换', 'Cyber Week 多买退回，未拆塑封条码核验直接回架'),
        ('TK-100', '早教原木积木', '常规完好退换', '礼物买重未拆封，完好核验回仓'),
        ('SW-60', '感官安抚球礼盒', '高敏安全件', '接缝线头疑虑，质检专员拍照建档隔离'),
    ]
    channels = ['Shopify US (BORIS)', 'TikTok Shop US (BORIS)', 'Amazon US (退店)', 'POS门店直退']
    idx = 1
    for sid in ['LA-P01', 'NY-P01', 'SEA-P01']:
        for k in range(12):
            dt = DAYS[k % 7][0]
            sh = SHIFTS[(k + idx) % 3][0]
            sku, name, rtype, desc = skus[(idx + k) % len(skus)]
            ch = channels[(idx + k * 3) % len(channels)]
            mins = STD_MIN['ret_safety'] if rtype == '高敏安全件' else (
                STD_MIN['ret_open'] if rtype == '拆封待复检' else STD_MIN['ret_std'])
            decision = '隔离留证/报废登记' if rtype == '高敏安全件' else (
                '消杀复核/折价或报废' if rtype == '拆封待复检' else '核验合格二次上架')
            samples.append([
                f'RT-2512-{idx:03d}', sid, dt, sh, ch, sku, name, rtype, mins, decision, desc
            ])
            idx += 1
    return samples


def build_sku_ref():
    """生成附件03 Sheet3 棉朵BloomBaby北美圣诞礼盒与BOPIS高频SKU参考表。"""
    return [
        ['BB-1000', '轻便婴儿车', '出行大件', 199.00, '大件体验咨询+大件礼盒封装+大件库位自提', 'SA/GP/BP', '22/18/16分钟'],
        ['CS-200', '提篮式安全座椅', '出行大件', 139.00, 'ISOFix试装演示+大件库位自提+安全卡扣复检', 'SA/BP/RQ', '22/16/24分钟'],
        ['MB-300', '新生儿提篮', '出行大件', 119.00, '提篮礼盒封装+大件库位自提', 'GP/BP', '18/16分钟'],
        ['BF-150', '防胀气玻璃奶瓶套装', '喂养', 34.00, '标准礼盒组合+拆封卫生质检', 'GP/RQ', '8/16分钟'],
        ['FM-02', '智能辅食机', '喂养', 89.00, '定制贺卡礼盒+多件复合BOPIS+试用退货复检', 'GP/BP/RQ', '14/11/16分钟'],
        ['SC-250', '重力吸管杯', '喂养', 18.00, '标准礼盒凑单+单件快提BOPIS', 'GP/BP', '8/6分钟'],
        ['BS-4', '有机棉婴儿床品四件套', '家居', 68.00, '定制刺绣贺卡礼盒+完好未拆退换', 'GP/RQ', '14/9分钟'],
        ['CM-90', '护脊婴儿床垫', '家居', 115.00, '大件库位BOPIS自提+体验讲解', 'BP/SA', '16/22分钟'],
        ['BS-300', '二合一婴儿洗护礼盒', '洗护', 32.00, '圣诞热销标准礼盒+单件快提', 'GP/BP', '8/6分钟'],
        ['TK-100', '早教原木积木礼盒', '玩具', 42.00, '圣诞定制贺卡礼盒+多件BOPIS核销', 'GP/BP', '14/11分钟'],
        ['SW-60', '感官安抚球套装', '玩具', 26.00, '单件快提+疑似线头高敏质检', 'BP/RQ', '6/24分钟'],
    ]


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


def aggregate_all(records, computed):
    """聚合日度、分店周度、3店全周汇总与优化测算（全部由63条班次明细真实聚合）。"""
    rows = [dict(rec=r, res=c) for r, c in zip(records, computed)]

    # 1. 日度聚合 (21行)
    daily = []
    for sid in ['LA-P01', 'NY-P01', 'SEA-P01']:
        st = STORES[sid]
        for dt, wk in DAYS:
            sub = [x for x in rows if x['rec']['store'] == sid and x['rec']['date'] == dt]
            gross = round(sum(x['rec']['gross_sales'] for x in sub), 2)
            ret_ded = round(sum(x['rec']['ret_deduction'] for x in sub), 2)
            net_sales = round(sum(x['rec']['net_sales'] for x in sub), 2)
            foot = sum(x['rec']['footfall'] for x in sub)
            gifts = sum(x['rec']['gift_total'] for x in sub)
            rets = sum(x['rec']['ret_total'] for x in sub)
            bopis = sum(x['rec']['bopis_total'] for x in sub)
            pure_sa = sum(x['res']['pure']['POS-SA'] for x in sub)
            pure_gp = sum(x['res']['pure']['POS-GP'] for x in sub)
            pure_rq = sum(x['res']['pure']['POS-RQ'] for x in sub)
            pure_bp = sum(x['res']['pure']['POS-BP'] for x in sub)
            pure_tot = sum(x['res']['total_pure'] for x in sub)
            buf_tot = sum(x['res']['buffered_hrs'] for x in sub)
            hc_sa = sum(x['res']['hc']['POS-SA'] for x in sub)
            hc_gp = sum(x['res']['hc']['POS-GP'] for x in sub)
            hc_rq = sum(x['res']['hc']['POS-RQ'] for x in sub)
            hc_bp = sum(x['res']['hc']['POS-BP'] for x in sub)
            hc_tot = sum(x['res']['total_hc'] for x in sub)
            paid_hrs = sum(x['res']['paid_hrs'] for x in sub)
            labor_cost = round(sum(x['res']['labor_cost'] for x in sub), 2)
            splh = net_sales / paid_hrs
            labor_pct = labor_cost / net_sales
            warn_flags = []
            if splh < st['splh_min']:
                warn_flags.append(f'SPLH低于${st["splh_min"]:.0f}')
            if labor_pct > st['labor_max']:
                warn_flags.append(f'Labor%超{st["labor_max"]*100:.1f}%')
            status = '预警(' + '&'.join(warn_flags) + ')' if warn_flags else '达标'
            daily.append(dict(
                store=sid, date=dt, weekday=wk, foot=foot, gifts=gifts, rets=rets, bopis=bopis,
                gross=gross, ret_ded=ret_ded, net_sales=net_sales,
                pure_sa=pure_sa, pure_gp=pure_gp, pure_rq=pure_rq, pure_bp=pure_bp,
                pure_tot=pure_tot, buf_tot=buf_tot,
                hc_sa=hc_sa, hc_gp=hc_gp, hc_rq=hc_rq, hc_bp=hc_bp, hc_tot=hc_tot,
                paid_hrs=paid_hrs, labor_cost=labor_cost, splh=splh, labor_pct=labor_pct,
                status=status, is_alert=bool(warn_flags),
            ))

    # 2. 分店周度聚合 (3行)
    stores_agg = {}
    for sid in ['LA-P01', 'NY-P01', 'SEA-P01']:
        st = STORES[sid]
        sub = [x for x in rows if x['rec']['store'] == sid]
        d_sub = [d for d in daily if d['store'] == sid]
        gross = round(sum(x['rec']['gross_sales'] for x in sub), 2)
        ret_ded = round(sum(x['rec']['ret_deduction'] for x in sub), 2)
        net_sales = round(sum(x['rec']['net_sales'] for x in sub), 2)
        foot = sum(x['rec']['footfall'] for x in sub)
        reg_ord = sum(x['rec']['reg_orders'] for x in sub)
        demos = sum(x['rec']['big_demos'] for x in sub)
        gifts = sum(x['rec']['gift_total'] for x in sub)
        rets = sum(x['rec']['ret_total'] for x in sub)
        boris = sum(x['rec']['boris_cnt'] for x in sub)
        bopis = sum(x['rec']['bopis_total'] for x in sub)
        pure_by_role = {r: sum(x['res']['pure'][r] for x in sub) for r in ROLES}
        pure_tot = sum(pure_by_role.values())
        buf_tot = sum(x['res']['buffered_hrs'] for x in sub)
        hc_by_role = {r: sum(x['res']['hc'][r] for x in sub) for r in ROLES}
        hc_tot = sum(hc_by_role.values())
        paid_hrs = sum(x['res']['paid_hrs'] for x in sub)
        labor_cost = round(sum(x['res']['labor_cost'] for x in sub), 2)
        splh = net_sales / paid_hrs
        labor_pct = labor_cost / net_sales
        alert_days = [d['date'] for d in d_sub if d['is_alert']]
        flags = []
        if splh < st['splh_min']:
            flags.append(f'周SPLH<{st["splh_min"]:.0f}')
        if labor_pct > st['labor_max']:
            flags.append(f'周Labor%>{st["labor_max"]*100:.1f}%')
        stores_agg[sid] = dict(
            store=sid, name=st['name'], foot=foot, reg_orders=reg_ord, big_demos=demos,
            gifts=gifts, rets=rets, boris=boris, bopis=bopis,
            gross=gross, ret_ded=ret_ded, net_sales=net_sales,
            pure_by_role=pure_by_role, pure_tot=pure_tot, buf_tot=buf_tot,
            hc_by_role=hc_by_role, hc_tot=hc_tot, paid_hrs=paid_hrs, labor_cost=labor_cost,
            splh=splh, labor_pct=labor_pct, alert_days=alert_days,
            week_status='预警(' + '&'.join(flags) + ')' if flags else '达标',
        )

    # 3. 策略A/B可验证排班优化测算（两阶段无冲突：仅针对触发SPLH/Labor%人效预警的班次）
    # 阶段1 策略A：同班次 POS-SA 富余有效工时足以全额吸收某非底线专岗(HC=1)的纯作业工时 -> 撤除该专岗4h
    # 阶段2 策略B：早班低负载专岗(HC=1, 利用率<55%, 非SA)顺延至同店当日未被策略A撤除的中班同岗位富余有效工时 -> 撤除早班4h
    opt_actions = []
    removed_roles = set()
    for sid in ['LA-P01', 'NY-P01', 'SEA-P01']:
        for dt, wk in DAYS:
            day_shifts = {x['rec']['shift']: x for x in rows if x['rec']['store'] == sid and x['rec']['date'] == dt}
            for sh_name in ['早班', '中班', '晚班']:
                res = day_shifts[sh_name]['res']
                if not res['eff_alerts']:
                    continue
                sa_slack = res['hc']['POS-SA'] * EFF_HRS_PER_HC - res['adj_pure']['POS-SA']
                for r in ['POS-GP', 'POS-BP', 'POS-RQ']:
                    if res['hc'][r] == 1 and 0 < res['adj_pure'][r] <= sa_slack:
                        loaded = STORES[sid]['wages'][r] * (1.0 + STORES[sid]['burden'])
                        save_cost = round(SHIFT_PAID_HRS * loaded, 2)
                        opt_actions.append(dict(
                            store=sid, date=dt, weekday=wk, shift=sh_name, role=r,
                            strategy='策略A:同班SA余量跨岗吸纳',
                            task_hrs=round(res['adj_pure'][r], 2),
                            saved_hc=1, saved_hrs=SHIFT_PAID_HRS, saved_cost=save_cost,
                            detail=f'SA可用余量{sa_slack:.2f}h >= {r}纯工时{res["adj_pure"][r]:.2f}h，跨岗兼任释放1个4h班次',
                        ))
                        sa_slack -= res['adj_pure'][r]
                        removed_roles.add((sid, dt, sh_name, r))
            # 阶段2：早班顺延至中班未撤除且有富余的同岗位
            early_res = day_shifts['早班']['res']
            mid_res = day_shifts['中班']['res']
            if early_res['eff_alerts']:
                for r in ['POS-GP', 'POS-RQ', 'POS-BP']:
                    if (sid, dt, '早班', r) in removed_roles or early_res['hc'][r] != 1:
                        continue
                    if (sid, dt, '中班', r) in removed_roles or mid_res['hc'][r] < 1:
                        continue
                    mid_slack = mid_res['hc'][r] * EFF_HRS_PER_HC - mid_res['adj_pure'][r]
                    if 0 < early_res['adj_pure'][r] < 1.925 and early_res['adj_pure'][r] <= mid_slack:
                        loaded = STORES[sid]['wages'][r] * (1.0 + STORES[sid]['burden'])
                        save_cost = round(SHIFT_PAID_HRS * loaded, 2)
                        opt_actions.append(dict(
                            store=sid, date=dt, weekday=wk, shift='早班', role=r,
                            strategy='策略B:早班低载波次顺延至中班余量',
                            task_hrs=round(early_res['adj_pure'][r], 2),
                            saved_hc=1, saved_hrs=SHIFT_PAID_HRS, saved_cost=save_cost,
                            detail=f'早班{r}仅{early_res["adj_pure"][r]:.2f}h(利用率{early_res["adj_pure"][r]/EFF_HRS_PER_HC*100:.1f}%)，中班同岗余量{mid_slack:.2f}h可完整承接',
                        ))
                        removed_roles.add((sid, dt, '早班', r))

    opt_actions.sort(key=lambda a: (['LA-P01', 'NY-P01', 'SEA-P01'].index(a['store']), a['date'], ['早班', '中班', '晚班'].index(a['shift']), a['role']))

    return rows, daily, stores_agg, opt_actions


def generate_attachments(records, computed):
    # ---------- 附件01 北美门店与营业配置档案 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    st_rows = []
    for sid in ['LA-P01', 'NY-P01', 'SEA-P01']:
        s = STORES[sid]
        st_rows.append([
            sid, s['name'], s['city'], s['tz'], s['open_hours'], s['area_sqft'],
            s['profile'], f'{s["splh_min"]:.2f}', f'{s["labor_max"]*100:.1f}%', f'{s["burden"]*100:.1f}%'
        ])
    write_table(wb, '门店基础档案', f'棉朵BloomBaby 北美3合作店基础配置档案（{PERIOD} · USD口径）',
                ['门店编码', '门店名称', '城市/州', '本地时区', '营业时间', '面积sqft',
                 '圣诞与退换货季节特征', 'SPLH目标下限(USD/h)', 'Labor%警戒上限', '税费福利附加率'],
                st_rows, [10, 26, 20, 12, 18, 10, 44, 18, 14, 14])

    shift_rows = [
        ['早班', '09:00-13:00', 4.0, 0.5, 3.50, '87.5%', '全员带薪15min工间休+15min开店巡检交接'],
        ['中班', '13:00-17:00', 4.0, 0.5, 3.50, '87.5%', '午高峰客流/BOPIS/礼盒核心作业班次'],
        ['晚班', '17:00-21:00', 4.0, 0.5, 3.50, '87.5%', '下班礼盒采购与闭店盘点清理班次'],
    ]
    write_table(wb, '班次与工时系数', '门店三班次时段与有效工时转换参数',
                ['班次', '本地时段', '付费时长(h)', '休息交接缓冲(h)', '有效作业时长(h)', '有效工时率', '说明'],
                shift_rows, [10, 14, 12, 16, 16, 12, 46])

    wage_rows = []
    for sid in ['LA-P01', 'NY-P01', 'SEA-P01']:
        s = STORES[sid]
        for r in ROLES:
            base = s['wages'][r]
            loaded = round(base * (1.0 + s['burden']), 3)
            shift_cost = round(SHIFT_PAID_HRS * base * (1.0 + s['burden']), 2)
            wage_rows.append([
                sid, r, ROLE_META[r]['name'], ROLE_META[r]['driver'], ROLE_META[r]['min_hc'],
                f'{base:.2f}', f'{s["burden"]*100:.1f}%', f'{loaded:.3f}', f'{shift_cost:.2f}'
            ])
    write_table(wb, '岗位与时薪成本', '分店分岗位基础时薪、税费附加率与全口径单班次成本(USD)',
                ['门店编码', '岗位编码', '岗位名称', '对应任务动因', '单班次最低底线',
                 '基础时薪(USD)', '税费附加率', '全口径时薪(USD)', '单班次4h成本(USD)'],
                wage_rows, [10, 10, 16, 22, 14, 14, 12, 16, 18])
    wb.save(os.path.join(ATT, '附件01_北美门店与营业配置档案.xlsx'))

    # ---------- 附件02 门店分日分班次销售与客流流水 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sf_rows = [[
        r['store'], r['date'], r['weekday'], r['shift'], r['span'],
        r['footfall'], r['reg_orders'], r['big_demos'],
        round(r['gross_sales'], 2), round(r['ret_deduction'], 2), round(r['net_sales'], 2)
    ] for r in records]
    write_table(wb, '分班次客流与销售流水', f'北美3店分日分班次客流与销售流水（{PERIOD} · 63班次 · USD）',
                ['门店编码', '日期', '星期', '班次', '本地时段', '进店客流人次',
                 '常规成交订单数', '大件体验咨询单数', '毛销售额(USD)', '门店退货冲减(USD)', '净销售额(USD)'],
                sf_rows, [10, 12, 8, 8, 14, 14, 14, 16, 14, 16, 14])

    day_rows = []
    for sid in ['LA-P01', 'NY-P01', 'SEA-P01']:
        for dt, wk in DAYS:
            sub = [r for r in records if r['store'] == sid and r['date'] == dt]
            day_rows.append([
                sid, dt, wk,
                sum(r['footfall'] for r in sub),
                sum(r['reg_orders'] for r in sub),
                sum(r['big_demos'] for r in sub),
                round(sum(r['gross_sales'] for r in sub), 2),
                round(sum(r['ret_deduction'] for r in sub), 2),
                round(sum(r['net_sales'] for r in sub), 2),
            ])
    write_table(wb, '分店分日销售汇总', '北美3店分日销售与客流汇总（由班次流水直接汇总 · USD）',
                ['门店编码', '日期', '星期', '日进店客流', '日成交订单', '日大件体验单',
                 '日毛销售额(USD)', '日退货冲减(USD)', '日净销售额(USD)'],
                day_rows, [10, 12, 8, 12, 12, 12, 16, 16, 16])
    wb.save(os.path.join(ATT, '附件02_门店分日分班次销售与客流流水.xlsx'))

    # ---------- 附件03 圣诞礼盒与BOPIS订单任务明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    gf_rows = [[
        r['store'], r['date'], r['weekday'], r['shift'],
        r['gift_std'], r['gift_custom'], r['gift_big'], r['gift_total']
    ] for r in records]
    write_table(wb, '礼盒包装任务统计', f'圣诞季分店分班次礼盒定制包装任务量（{PERIOD} · 63班次）',
                ['门店编码', '日期', '星期', '班次', '标准圣诞礼盒(单)', '定制刺绣贺卡礼盒(单)',
                 '大件礼盒封装(单)', '合计礼盒单数'],
                gf_rows, [10, 12, 8, 8, 16, 20, 16, 14])

    bp_rows = [[
        r['store'], r['date'], r['weekday'], r['shift'],
        r['bopis_single'], r['bopis_multi'], r['bopis_big'], r['bopis_total']
    ] for r in records]
    write_table(wb, 'BOPIS自提订单统计', f'BOPIS/到店自提分店分班次拣货核销单量（{PERIOD} · 63班次）',
                ['门店编码', '日期', '星期', '班次', '单件快提(单)', '多件复合自提(单)',
                 '大件库位自提(单)', '合计BOPIS单数'],
                bp_rows, [10, 12, 8, 8, 14, 16, 16, 14])

    write_table(wb, '节日SKU任务映射参考', '棉朵BloomBaby 北美圣诞季高频SKU与作业任务映射',
                ['SKU编码', '商品名称', '一级类目', '参考零售价(USD)', '核心触发场景', '涉及岗位', '对应分钟标准'],
                build_sku_ref(), [10, 22, 12, 14, 38, 12, 16])
    wb.save(os.path.join(ATT, '附件03_圣诞礼盒与BOPIS订单任务明细.xlsx'))

    # ---------- 附件04 CyberWeek退换货与售后质检流水 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rt_rows = [[
        r['store'], r['date'], r['weekday'], r['shift'],
        r['ret_std'], r['ret_open'], r['ret_safety'], r['ret_total'], r['boris_cnt']
    ] for r in records]
    write_table(wb, '分班次退换货质检汇总', f'Cyber Week后退换货潮分店分班次质检量（{PERIOD} · 63班次）',
                ['门店编码', '日期', '星期', '班次', '常规完好退换(单)', '拆封待复检(单)',
                 '高敏安全件(单)', '退换货总单数', '其中BORIS网购到店退换(单)'],
                rt_rows, [10, 12, 8, 8, 16, 14, 14, 14, 24])

    write_table(wb, '重点异常退换抽样明细', 'Cyber Week 后重点退换货质检抽样台账（母婴安全二次上架管控）',
                ['质检单号', '门店编码', '日期', '班次', '来源渠道', 'SKU编码', '商品名称',
                 '质检分类', '标准耗时(分)', '定级结论', '质检判定摘要'],
                build_sample_returns(), [16, 10, 12, 8, 22, 10, 20, 14, 12, 20, 44])
    wb.save(os.path.join(ATT, '附件04_CyberWeek退换货与售后质检流水.xlsx'))

    # ---------- 附件05 工时动因标准与需求测算规则 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    std_rows = [
        ['M1_销售接待与大件咨询', 'POS-SA', '进店客流基础接待', '进店客流人次', STD_MIN['footfall'], '分/人次', '迎宾、货架指引与日常理货巡检'],
        ['M1_销售接待与大件咨询', 'POS-SA', '常规成交收银结算', '常规成交订单数', STD_MIN['reg_order'], '分/单', 'POS结账、会员积分与基础装袋'],
        ['M1_销售接待与大件咨询', 'POS-SA', '大件体验试推与讲解', '大件体验咨询单数', STD_MIN['big_demo'], '分/单', '婴儿车折叠试推、安全座椅ISOFix指导'],
        ['M2_圣诞礼品定制包装', 'POS-GP', '标准圣诞礼盒封装', '标准圣诞礼盒单数', STD_MIN['gift_std'], '分/单', '常规礼盒组配、内衬与封贴'],
        ['M2_圣诞礼品定制包装', 'POS-GP', '定制刺绣贺卡礼盒', '定制刺绣贺卡礼盒单数', STD_MIN['gift_custom'], '分/单', '手写/定制贺卡、丝带系扎与姓名贴'],
        ['M2_圣诞礼品定制包装', 'POS-GP', '大件礼盒防护包装', '大件礼盒封装单数', STD_MIN['gift_big'], '分/单', '婴儿车/提篮礼套外裹与防撞丝带'],
        ['M3_CyberWeek退换货质检', 'POS-RQ', '常规完好退换核验', '常规完好退换单数', STD_MIN['ret_std'], '分/单', '未拆封扫码核对、回架与系统退款'],
        ['M3_CyberWeek退换货质检', 'POS-RQ', '拆封待复检评估', '拆封待复检单数', STD_MIN['ret_open'], '分/单', '配件清点、卫生消杀重装或降级评估'],
        ['M3_CyberWeek退换货质检', 'POS-RQ', '高敏安全件隔离复检', '高敏安全件单数', STD_MIN['ret_safety'], '分/单', '卡扣/批次核查、拍照留证、不可二次上架'],
        ['M4_BOPIS自提拣货核销', 'POS-BP', '单件快提自提', '单件快提单数', STD_MIN['bopis_single'], '分/单', '库位拣取、扫码入柜与核销交付'],
        ['M4_BOPIS自提拣货核销', 'POS-BP', '多件复合自提', '多件复合自提单数', STD_MIN['bopis_multi'], '分/单', '≥3件订单混装复核、合单暂存与核销'],
        ['M4_BOPIS自提拣货核销', 'POS-BP', '大件库位自提', '大件库位自提单数', STD_MIN['bopis_big'], '分/单', '推车出库、外箱核验与协助装车'],
    ]
    write_table(wb, '任务动因工时标准', '四项多任务工时动因单件作业标准（REQ-01）',
                ['任务动因模块', '主责岗位', '细分作业项', '业务驱动指标', '标准时长', '单位', '作业内容与母婴管控要求'],
                std_rows, [22, 10, 20, 20, 10, 10, 44])

    rule_rows = [
        ['REQ-01', '多任务纯工时拆解', '四项动因纯作业工时(h)=Σ(各细分业务量×标准分钟)÷60；全流程保留精确浮点运算，展示保留2位小数。', '工时源头不可遗漏'],
        ['REQ-02', '有效工时转换系数', '单班次付费时长=4.0h；有效工时利用率=87.5%（含0.5h带薪休息与交接），即单人次有效作业工时=3.50h；理论需求人次=纯作业工时÷3.50（等价于含缓冲工时÷4.0）。', '不可直接按4.0h除纯工时'],
        ['REQ-03', '开闭店安全底线', 'POS-SA（门店导购顾问）每店每班次最低配置 1 人，保障营业期间迎宾、收银常驻与安全双防底线。', '即使SA理论人次<1亦兜底为1'],
        ['REQ-04', '零星兼岗归并与0.25取整', '非底线专岗(POS-GP/RQ/BP)若 0<理论人次<0.25，不单设专岗(建议0人)，其纯作业工时全额归并至同店同班次POS-SA兼担后重算SA理论人次；各有效岗位按小数≥0.25向上取整、<0.25向下取整。', '确保工时100%守恒且避免极低效碎班'],
        ['REQ-05', '排班付费工时与人工成本', '班次排班付费工时=Σ(各岗位建议人次×4.0h)；班次人工成本(USD)=Σ(岗位建议人次×4.0h×基础时薪×(1+税费附加率))。', '按取整后实际排班人次核算工资'],
        ['REQ-06', 'SPLH与Labor%加权口径', 'SPLH=净销售额(USD)÷排班付费工时；Labor%=人工成本(USD)÷净销售额(USD)；净销售额=毛销售额-门店退货冲减。周/总计须按分子分母汇总后相除，禁止对日均率简单算术平均。', '退货冲减直接拉低净销售'],
        ['REQ-07', '人效预警与高负荷阈值', 'LA-P01(SPLH≥$145, Labor%≤19.5%)；NY-P01(SPLH≥$165, Labor%≤20.0%)；SEA-P01(SPLH≥$140, Labor%≤19.0%)；单岗饱和度(理论FTE÷建议人次)>108%标记单岗高负荷风险（即小数<0.25向下取整挤压缓冲）。', '任一项不达标即触发预警'],
        ['REQ-08', '北美USD独立口径边界', '本题仅核算北美3合作店2025-12-01~12-07多任务动因工时需求，全程USD口径（参考汇率USD/CNY=7.10仅作汇报折算注记），严禁混入国内直营店或排队论模型。', '跨区域口径隔离'],
    ]
    write_table(wb, '需求测算与人效规则', '门店岗位需求与人效测算规则 REQ-01~08',
                ['规则编号', '规则名称', '规则正文与公式口径', '执行约束'],
                rule_rows, [10, 22, 92, 28])

    dict_rows = [
        ['总览与分店周汇总', '是', '3店+全区合计：客流/订单/礼盒/退换/BOPIS量、毛/退/净销售额、四维纯工时、含缓冲工时、总人次、付费工时、人工成本、SPLH、Labor%、达标判定'],
        ['分店分日需求与人效', '是', '21行(3店×7天)：分日净销售、四岗纯工时与建议人次、付费工时、人工成本、SPLH、Labor%、预警状态'],
        ['分班次岗位需求明细', '是', '63行(3店×7天×3班)：M1~M4纯工时、兼岗归并工时、理论FTE、建议人次(SA/GP/RQ/BP)、付费工时、成本、SPLH、Labor%、命中规则'],
        ['工时动因拆解与归并核验', '是', '动因工时结构占比+REQ-04零星兼岗归并清单+归并前后总纯工时守恒检验(差值=0.00h)'],
        ['人效预警与排班优化建议', '是', 'REQ-07全部预警日/班次清单 + 策略A(同班SA余量跨岗吸纳)/策略B(早班低载波次顺延中班)可量化优化效果'],
        ['口径说明与数据血缘', '是', 'REQ-01~08公式字典、各店时薪/附加率/阈值、USD口径与汇率锚点7.10、附件01~05血缘映射'],
    ]
    write_table(wb, '输出台账字段字典', '交付台账6个工作表结构与必填审计字段',
                ['工作表名称', '必填', '核心审计内容要求'], dict_rows, [24, 8, 90])
    wb.save(os.path.join(ATT, '附件05_工时动因标准与需求测算规则.xlsx'))


def generate_deliverable(rows, daily, stores_agg, opt_actions):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # ---------- Sheet 1: 总览与分店周汇总 ----------
    s1_rows = []
    for sid in ['LA-P01', 'NY-P01', 'SEA-P01']:
        a = stores_agg[sid]
        st = STORES[sid]
        s1_rows.append([
            sid, a['name'], a['foot'], a['gifts'], a['rets'], a['boris'], a['bopis'],
            round(a['gross'], 2), round(a['ret_ded'], 2), round(a['net_sales'], 2),
            round(a['pure_by_role']['POS-SA'], 2), round(a['pure_by_role']['POS-GP'], 2),
            round(a['pure_by_role']['POS-RQ'], 2), round(a['pure_by_role']['POS-BP'], 2),
            round(a['pure_tot'], 2), round(a['buf_tot'], 2),
            a['hc_by_role']['POS-SA'], a['hc_by_role']['POS-GP'],
            a['hc_by_role']['POS-RQ'], a['hc_by_role']['POS-BP'], a['hc_tot'],
            round(a['paid_hrs'], 1), round(a['labor_cost'], 2),
            round(a['splh'], 2), f'{a["labor_pct"]*100:.2f}%',
            f'≥{st["splh_min"]:.0f} / ≤{st["labor_max"]*100:.1f}%', a['week_status']
        ])

    # 北美3店全周合计行
    tot_gross = round(sum(stores_agg[s]['gross'] for s in STORES), 2)
    tot_ret_ded = round(sum(stores_agg[s]['ret_ded'] for s in STORES), 2)
    tot_net = round(sum(stores_agg[s]['net_sales'] for s in STORES), 2)
    tot_paid = sum(stores_agg[s]['paid_hrs'] for s in STORES)
    tot_cost = round(sum(stores_agg[s]['labor_cost'] for s in STORES), 2)
    tot_pure = sum(stores_agg[s]['pure_tot'] for s in STORES)
    tot_buf = sum(stores_agg[s]['buf_tot'] for s in STORES)
    tot_hc = sum(stores_agg[s]['hc_tot'] for s in STORES)
    tot_splh = tot_net / tot_paid
    tot_lpct = tot_cost / tot_net
    s1_rows.append([
        'TOTAL', '北美3店全周合计',
        sum(stores_agg[s]['foot'] for s in STORES),
        sum(stores_agg[s]['gifts'] for s in STORES),
        sum(stores_agg[s]['rets'] for s in STORES),
        sum(stores_agg[s]['boris'] for s in STORES),
        sum(stores_agg[s]['bopis'] for s in STORES),
        tot_gross, tot_ret_ded, tot_net,
        round(sum(stores_agg[s]['pure_by_role']['POS-SA'] for s in STORES), 2),
        round(sum(stores_agg[s]['pure_by_role']['POS-GP'] for s in STORES), 2),
        round(sum(stores_agg[s]['pure_by_role']['POS-RQ'] for s in STORES), 2),
        round(sum(stores_agg[s]['pure_by_role']['POS-BP'] for s in STORES), 2),
        round(tot_pure, 2), round(tot_buf, 2),
        sum(stores_agg[s]['hc_by_role']['POS-SA'] for s in STORES),
        sum(stores_agg[s]['hc_by_role']['POS-GP'] for s in STORES),
        sum(stores_agg[s]['hc_by_role']['POS-RQ'] for s in STORES),
        sum(stores_agg[s]['hc_by_role']['POS-BP'] for s in STORES),
        tot_hc, round(tot_paid, 1), tot_cost,
        round(tot_splh, 2), f'{tot_lpct*100:.2f}%',
        '加权汇总口径', f'周均CNY参考¥{tot_net*FX_USD_CNY:,.0f}'
    ])
    write_table(wb, '总览与分店周汇总',
                f'棉朵BloomBaby 北美3合作店多任务岗位需求与人效周度总览（{PERIOD} · USD）',
                ['门店编码', '门店名称', '进店客流', '礼盒单量', '退换总单', '其中BORIS', 'BOPIS单量',
                 '毛销售额(USD)', '退货冲减(USD)', '净销售额(USD)',
                 'M1销售纯工时', 'M2礼盒纯工时', 'M3质检纯工时', 'M4自提纯工时',
                 '纯工时合计', '含缓冲工时', 'SA人次', 'GP人次', 'RQ人次', 'BP人次', '总需求人次',
                 '排班付费工时', '人工成本(USD)', '周SPLH(USD/h)', '周Labor%', '门店目标阈值', '周度状态'],
                s1_rows, [10, 22, 10, 10, 10, 10, 10, 14, 14, 14, 12, 12, 12, 12, 12, 12, 8, 8, 8, 8, 10, 12, 14, 14, 10, 18, 20])

    # ---------- Sheet 2: 分店分日需求与人效 ----------
    s2_rows = [[
        d['store'], d['date'], d['weekday'], d['foot'], d['gifts'], d['rets'], d['bopis'],
        d['gross'], d['ret_ded'], d['net_sales'],
        round(d['pure_sa'], 2), round(d['pure_gp'], 2), round(d['pure_rq'], 2), round(d['pure_bp'], 2),
        round(d['pure_tot'], 2), round(d['buf_tot'], 2),
        d['hc_sa'], d['hc_gp'], d['hc_rq'], d['hc_bp'], d['hc_tot'],
        round(d['paid_hrs'], 1), d['labor_cost'], round(d['splh'], 2), f'{d["labor_pct"]*100:.2f}%',
        d['status']
    ] for d in daily]
    write_table(wb, '分店分日需求与人效',
                f'北美3店分日岗位需求、付费工时、SPLH与Labor%台账（{PERIOD} · 21店日 · USD）',
                ['门店编码', '日期', '星期', '客流', '礼盒单', '退换单', 'BOPIS单',
                 '毛销售额(USD)', '退货冲减(USD)', '净销售额(USD)',
                 'SA纯工时', 'GP纯工时', 'RQ纯工时', 'BP纯工时', '纯工时合计', '含缓冲工时',
                 'SA人次', 'GP人次', 'RQ人次', 'BP人次', '日需求人次',
                 '付费工时', '人工成本(USD)', '日SPLH(USD/h)', '日Labor%', '预警判定'],
                s2_rows, [10, 12, 8, 8, 8, 8, 8, 14, 14, 14, 10, 10, 10, 10, 11, 11, 8, 8, 8, 8, 10, 10, 14, 13, 10, 22])

    # ---------- Sheet 3: 分班次岗位需求明细 ----------
    s3_rows = []
    for x in rows:
        r, res = x['rec'], x['res']
        tags = '；'.join(res['rule_tags'] + res['alert_reasons']) if (res['rule_tags'] or res['alert_reasons']) else '标准取整达标'
        s3_rows.append([
            r['store'], r['date'], r['weekday'], r['shift'], r['span'], round(r['net_sales'], 2),
            round(res['pure']['POS-SA'], 2), round(res['pure']['POS-GP'], 2),
            round(res['pure']['POS-RQ'], 2), round(res['pure']['POS-BP'], 2),
            round(res['merged_total'], 2),
            round(res['adj_fte']['POS-SA'], 2), round(res['adj_fte']['POS-GP'], 2),
            round(res['adj_fte']['POS-RQ'], 2), round(res['adj_fte']['POS-BP'], 2),
            res['hc']['POS-SA'], res['hc']['POS-GP'], res['hc']['POS-RQ'], res['hc']['POS-BP'], res['total_hc'],
            round(res['paid_hrs'], 1), round(res['labor_cost'], 2),
            round(res['splh'], 2), f'{res["labor_pct"]*100:.2f}%', f'{res["utilization"]*100:.1f}%', tags
        ])
    write_table(wb, '分班次岗位需求明细',
                f'北美3店分班次四岗位需求测算与人效明细（63班次 · 含归并/保底/取整轨迹）',
                ['门店编码', '日期', '星期', '班次', '时段', '净销售额(USD)',
                 'M1纯工时', 'M2纯工时', 'M3纯工时', 'M4纯工时', '兼岗归并工时',
                 'SA理论FTE', 'GP理论FTE', 'RQ理论FTE', 'BP理论FTE',
                 'SA人次', 'GP人次', 'RQ人次', 'BP人次', '班次总人次',
                 '付费工时', '人工成本(USD)', '班次SPLH', '班次Labor%', '工时饱和度', '命中规则与预警'],
                s3_rows, [10, 12, 8, 8, 12, 13, 10, 10, 10, 10, 12, 10, 10, 10, 10, 8, 8, 8, 8, 10, 10, 13, 10, 10, 11, 32])

    # ---------- Sheet 4: 工时动因拆解与归并核验 ----------
    s4_rows = []
    for sid in ['LA-P01', 'NY-P01', 'SEA-P01']:
        a = stores_agg[sid]
        pt = a['pure_tot']
        for r in ROLES:
            rp = a['pure_by_role'][r]
            s4_rows.append([
                '动因结构汇总', sid, '-', '-', ROLE_META[r]['driver'], r,
                round(rp, 2), f'{rp/pt*100:.2f}%', a['hc_by_role'][r],
                f'{a["hc_by_role"][r]*SHIFT_PAID_HRS:.1f}', '全周动因占比核验'
            ])
    # 列出所有触发 REQ-04 兼岗归并或零需求的特殊班次 + 守恒校验
    for x in rows:
        r, res = x['rec'], x['res']
        if res['merged_from'] or any(res['pure'][k] == 0 for k in ROLES):
            for k in ['POS-GP', 'POS-RQ', 'POS-BP']:
                if k in res['merged_from']:
                    s4_rows.append([
                        'REQ-04兼岗归并', r['store'], r['date'], r['shift'],
                        ROLE_META[k]['driver'], k, round(res['pure'][k], 2),
                        f'FTE={res["raw_fte"][k]:.2f}<0.25', 0, '并入POS-SA',
                        f'归并前总纯工时={res["total_pure"]:.4f}h，归并后={sum(res["adj_pure"].values()):.4f}h（差=0.0000h）'
                    ])
                elif res['pure'][k] == 0:
                    s4_rows.append([
                        '零需求校验', r['store'], r['date'], r['shift'],
                        ROLE_META[k]['driver'], k, 0.00, '0.00%', 0, '0.0', '该班次无此任务单量，配置0人'
                    ])
    write_table(wb, '工时动因拆解与归并核验',
                '四项任务工时动因结构占比与 REQ-04 零星兼岗归并守恒审计表',
                ['记录类别', '门店编码', '日期', '班次', '任务动因', '岗位', '纯作业工时(h)',
                 '占比/理论FTE', '配置人次', '归属去向/工时', '守恒校验说明'],
                s4_rows, [16, 10, 12, 8, 22, 10, 13, 14, 10, 14, 46])

    # ---------- Sheet 5: 人效预警与排班优化建议 ----------
    s5_rows = []
    for act in opt_actions:
        s5_rows.append([
            '班次级优化释放', act['store'], act['date'], act['weekday'], act['shift'], act['role'],
            act['strategy'], act['task_hrs'], act['saved_hc'], act['saved_hrs'], act['saved_cost'], act['detail']
        ])
    # 汇总优化前后对比行
    tot_net_all = sum(stores_agg[s]['net_sales'] for s in STORES)
    tot_paid_all = sum(stores_agg[s]['paid_hrs'] for s in STORES)
    tot_cost_all = round(sum(stores_agg[s]['labor_cost'] for s in STORES), 2)
    tot_sv_hrs_all = 0.0
    tot_sv_cost_all = 0.0
    for sid in ['LA-P01', 'NY-P01', 'SEA-P01']:
        a = stores_agg[sid]
        s_acts = [x for x in opt_actions if x['store'] == sid]
        sv_hrs = sum(x['saved_hrs'] for x in s_acts)
        sv_cost = round(sum(x['saved_cost'] for x in s_acts), 2)
        tot_sv_hrs_all += sv_hrs
        tot_sv_cost_all += sv_cost
        new_paid = a['paid_hrs'] - sv_hrs
        new_cost = round(a['labor_cost'] - sv_cost, 2)
        new_splh = a['net_sales'] / new_paid
        new_lpct = new_cost / a['net_sales']
        s5_rows.append([
            '门店周度优化前后对比', sid, '2025-12-01~07', '全周', '-', '-',
            f'共释放{len(s_acts)}个4h低载班次', '-', len(s_acts), sv_hrs, sv_cost,
            f'SPLH: ${a["splh"]:.2f}→${new_splh:.2f} (目标≥${STORES[sid]["splh_min"]:.0f}); '
            f'Labor%: {a["labor_pct"]*100:.2f}%→{new_lpct*100:.2f}% (上限≤{STORES[sid]["labor_max"]*100:.1f}%)'
        ])
    tot_sv_cost_all = round(tot_sv_cost_all, 2)
    s5_rows.append([
        '北美3店合计优化对比', 'TOTAL', '2025-12-01~07', '全周', '-', '-',
        f'共释放{len(opt_actions)}个4h低载班次', '-', len(opt_actions), tot_sv_hrs_all, tot_sv_cost_all,
        f'SPLH: ${tot_net_all/tot_paid_all:.2f}→${tot_net_all/(tot_paid_all-tot_sv_hrs_all):.2f}; '
        f'Labor%: {tot_cost_all/tot_net_all*100:.2f}%→{(tot_cost_all-tot_sv_cost_all)/tot_net_all*100:.2f}%'
    ])
    for x in rows:
        r, res = x['rec'], x['res']
        for role in res['overload_roles']:
            sat = res['role_sat'][role] * 100
            s5_rows.append([
                '单岗高负荷风险(>108%)', r['store'], r['date'], r['weekday'], r['shift'], role,
                'REQ-04向下取整挤压缓冲', round(res['adj_pure'][role], 2), 0, 0.0, 0.0,
                f'理论FTE={res["adj_fte"][role]:.2f}向下取整为{res["hc"][role]}人(饱和度{sat:.1f}%)，建议邻班或同班富余岗位临时支援{round(res["adj_pure"][role]-res["hc"][role]*EFF_HRS_PER_HC,2):.2f}h'
            ])
    write_table(wb, '人效预警与排班优化建议',
                'REQ-07 人效预警归因与策略A/B可量化排班优化测算',
                ['条目类型', '门店编码', '日期', '星期', '班次', '调整岗位',
                 '优化策略', '原工时(h)', '释放人次', '节省工时(h)', '节省成本(USD)', '量化依据与改善结果'],
                s5_rows, [20, 10, 14, 8, 8, 10, 26, 10, 10, 12, 14, 56])

    # ---------- Sheet 6: 口径说明与数据血缘 ----------
    cal_rows = [
        ['M1~M4纯作业工时', '按附件05标准分钟×附件02/03/04细分单量÷60；全精度汇总后展示2位小数（分项显示加总可能存在±0.01h尾差）', 'REQ-01'],
        ['有效工时系数', '单班次4.0h含0.5h休息交接缓冲，有效工时利用率=87.5%（3.50h/人次）；理论FTE=纯工时÷3.50', 'REQ-02'],
        ['底线与取整兼岗', 'POS-SA每班次≥1人(REQ-03)；非SA专岗0<FTE<0.25并入SA工时池再按小数≥0.25进位取整(REQ-04)', 'REQ-03/04'],
        ['付费工时与成本', '排班付费工时=Σ(建议人次×4.0h)；人工成本=Σ(岗位付费工时×基础时薪×(1+税费附加率))', 'REQ-05'],
        ['SPLH与Labor%', 'SPLH=净销售额÷排班付费工时；Labor%=人工成本÷净销售额；净销售额=毛销售额-退货冲减', 'REQ-06'],
        ['分店人效阈值', 'LA-P01(≥$145/≤19.5%)；NY-P01(≥$165/≤20.0%)；SEA-P01(≥$140/≤19.0%)；单岗饱和度(FTE÷HC)>108%报高负荷', 'REQ-07'],
        ['币种与汇率边界', '北美3店全程USD美元核算；参考汇率USD/CNY=7.10仅用于跨区周报折算参考', 'REQ-08'],
        ['优化策略A/B', '策略A=同班SA富余工时吸纳专岗；策略B=早班低载(<55%)推迟至同日中班同岗富余容量', '本台账Sheet5'],
        ['数据血缘映射', '配置/时薪←附件01；客流/订单/净销售←附件02；礼盒/BOPIS←附件03；退换/BORIS←附件04；规则←附件05', '全部5份附件'],
    ]
    write_table(wb, '口径说明与数据血缘', '北美门店岗位需求测算口径字典与数据血缘说明',
                ['口径项', '公式/定义', '依据规则'], cal_rows, [20, 88, 16])

    wb.save(os.path.join(DEL, '北美门店多任务岗位需求与人效测算台账.xlsx'))


def build_stats(records, rows, daily, stores_agg, opt_actions):
    tot_gross = round(sum(stores_agg[s]['gross'] for s in STORES), 2)
    tot_ret_ded = round(sum(stores_agg[s]['ret_ded'] for s in STORES), 2)
    tot_net = round(sum(stores_agg[s]['net_sales'] for s in STORES), 2)
    tot_paid = round(sum(stores_agg[s]['paid_hrs'] for s in STORES), 1)
    tot_cost = round(sum(stores_agg[s]['labor_cost'] for s in STORES), 2)
    tot_pure = round(sum(stores_agg[s]['pure_tot'] for s in STORES), 2)
    tot_buf = round(sum(stores_agg[s]['buf_tot'] for s in STORES), 2)
    tot_hc = sum(stores_agg[s]['hc_tot'] for s in STORES)

    # 兼岗归并清单
    merges = []
    zero_slots = []
    floor_slots = []
    overload_slots = []
    for x in rows:
        r, res = x['rec'], x['res']
        if res['merged_from']:
            for k, hrs in res['merged_from'].items():
                merges.append(dict(
                    store=r['store'], date=r['date'], shift=r['shift'], role=k,
                    pure_hrs=round(hrs, 2), raw_fte=round(res['raw_fte'][k], 4)
                ))
        for k in ['POS-GP', 'POS-RQ', 'POS-BP']:
            if res['pure'][k] == 0:
                zero_slots.append(dict(store=r['store'], date=r['date'], shift=r['shift'], role=k))
        if res['adj_fte']['POS-SA'] < 1.0:
            floor_slots.append(dict(
                store=r['store'], date=r['date'], shift=r['shift'],
                adj_fte_sa=round(res['adj_fte']['POS-SA'], 3), hc_sa=res['hc']['POS-SA']
            ))
        for k in res['overload_roles']:
            overload_slots.append(dict(
                store=r['store'], date=r['date'], shift=r['shift'], role=k,
                adj_fte=round(res['adj_fte'][k], 3), hc=res['hc'][k],
                sat_pct=round(res['role_sat'][k] * 100, 1)
            ))

    opt_by_store = {}
    for sid in ['LA-P01', 'NY-P01', 'SEA-P01']:
        a = stores_agg[sid]
        s_acts = [x for x in opt_actions if x['store'] == sid]
        sv_hrs = round(sum(x['saved_hrs'] for x in s_acts), 1)
        sv_cost = round(sum(x['saved_cost'] for x in s_acts), 2)
        new_paid = round(a['paid_hrs'] - sv_hrs, 1)
        new_cost = round(a['labor_cost'] - sv_cost, 2)
        opt_by_store[sid] = dict(
            actions=len(s_acts), saved_hrs=sv_hrs, saved_cost=sv_cost,
            new_paid_hrs=new_paid, new_labor_cost=new_cost,
            new_splh=round(a['net_sales'] / new_paid, 2),
            new_labor_pct=round(new_cost / a['net_sales'] * 100, 2),
        )

    tot_sv_hrs = round(sum(x['saved_hrs'] for x in opt_actions), 1)
    tot_sv_cost = round(sum(x['saved_cost'] for x in opt_actions), 2)
    new_tot_paid = round(tot_paid - tot_sv_hrs, 1)
    new_tot_cost = round(tot_cost - tot_sv_cost, 2)

    return dict(
        tid=TID,
        scenario='北美3合作店Cyber Week后退换货潮+圣诞礼盒季多任务工时动因岗位需求测算',
        period=PERIOD,
        currency='USD',
        fx_usd_cny=FX_USD_CNY,
        shift_count=len(records),
        day_store_count=len(daily),
        eff_rate=EFF_RATE,
        shift_paid_hrs=SHIFT_PAID_HRS,
        eff_hrs_per_hc=EFF_HRS_PER_HC,
        merge_threshold=MERGE_THRESHOLD,
        round_threshold=ROUND_THRESHOLD,
        overall=dict(
            footfall=sum(stores_agg[s]['foot'] for s in STORES),
            reg_orders=sum(stores_agg[s]['reg_orders'] for s in STORES),
            big_demos=sum(stores_agg[s]['big_demos'] for s in STORES),
            gifts=sum(stores_agg[s]['gifts'] for s in STORES),
            returns=sum(stores_agg[s]['rets'] for s in STORES),
            boris_returns=sum(stores_agg[s]['boris'] for s in STORES),
            bopis=sum(stores_agg[s]['bopis'] for s in STORES),
            gross_sales=tot_gross,
            ret_deduction=tot_ret_ded,
            net_sales=tot_net,
            net_sales_cny_ref=round(tot_net * FX_USD_CNY, 2),
            pure_by_role={r: round(sum(stores_agg[s]['pure_by_role'][r] for s in STORES), 2) for r in ROLES},
            pure_total=tot_pure,
            buffered_total=tot_buf,
            hc_by_role={r: sum(stores_agg[s]['hc_by_role'][r] for s in STORES) for r in ROLES},
            hc_total=tot_hc,
            paid_hours=tot_paid,
            labor_cost=tot_cost,
            splh=round(tot_net / tot_paid, 2),
            labor_pct=round(tot_cost / tot_net * 100, 2),
        ),
        stores={
            sid: dict(
                name=stores_agg[sid]['name'],
                footfall=stores_agg[sid]['foot'],
                gifts=stores_agg[sid]['gifts'],
                returns=stores_agg[sid]['rets'],
                boris_returns=stores_agg[sid]['boris'],
                bopis=stores_agg[sid]['bopis'],
                gross_sales=round(stores_agg[sid]['gross'], 2),
                ret_deduction=round(stores_agg[sid]['ret_ded'], 2),
                net_sales=round(stores_agg[sid]['net_sales'], 2),
                pure_by_role={r: round(stores_agg[sid]['pure_by_role'][r], 2) for r in ROLES},
                pure_share_pct={r: round(stores_agg[sid]['pure_by_role'][r] / stores_agg[sid]['pure_tot'] * 100, 2) for r in ROLES},
                pure_total=round(stores_agg[sid]['pure_tot'], 2),
                buffered_total=round(stores_agg[sid]['buf_tot'], 2),
                hc_by_role=stores_agg[sid]['hc_by_role'],
                hc_total=stores_agg[sid]['hc_tot'],
                paid_hours=round(stores_agg[sid]['paid_hrs'], 1),
                labor_cost=round(stores_agg[sid]['labor_cost'], 2),
                splh=round(stores_agg[sid]['splh'], 2),
                labor_pct=round(stores_agg[sid]['labor_pct'] * 100, 2),
                splh_min=STORES[sid]['splh_min'],
                labor_max_pct=round(STORES[sid]['labor_max'] * 100, 1),
                week_status=stores_agg[sid]['week_status'],
                alert_days=stores_agg[sid]['alert_days'],
                alert_day_count=len(stores_agg[sid]['alert_days']),
            )
            for sid in ['LA-P01', 'NY-P01', 'SEA-P01']
        },
        daily_alerts=[
            dict(
                store=d['store'], date=d['date'], weekday=d['weekday'],
                net_sales=d['net_sales'], paid_hours=round(d['paid_hrs'], 1),
                labor_cost=d['labor_cost'], splh=round(d['splh'], 2),
                labor_pct=round(d['labor_pct'] * 100, 2), status=d['status']
            )
            for d in daily if d['is_alert']
        ],
        merges=merges,
        merge_count=len(merges),
        zero_slots=zero_slots,
        floor_slots=floor_slots,
        floor_slot_count=len(floor_slots),
        overload_slots=overload_slots,
        overload_slot_count=len(overload_slots),
        optimization=dict(
            action_count=len(opt_actions),
            saved_hc=len(opt_actions),
            saved_paid_hrs=tot_sv_hrs,
            saved_labor_cost=tot_sv_cost,
            new_paid_hours=new_tot_paid,
            new_labor_cost=new_tot_cost,
            new_splh=round(tot_net / new_tot_paid, 2),
            new_labor_pct=round(new_tot_cost / tot_net * 100, 2),
            by_store=opt_by_store,
            actions=opt_actions,
        ),
    )


def main():
    records = build_raw_records()
    computed = [compute_shift_demand(r) for r in records]
    rows, daily, stores_agg, opt_actions = aggregate_all(records, computed)

    generate_attachments(records, computed)
    generate_deliverable(rows, daily, stores_agg, opt_actions)
    stats = build_stats(records, rows, daily, stores_agg, opt_actions)

    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')

    print('=== GENERATED ===')
    print('Overall:', json.dumps(stats['overall'], ensure_ascii=False))
    for sid in ['LA-P01', 'NY-P01', 'SEA-P01']:
        print(sid, json.dumps(stats['stores'][sid], ensure_ascii=False))
    print('Daily alerts:', len(stats['daily_alerts']), [(a['store'], a['date'], a['splh'], a['labor_pct']) for a in stats['daily_alerts']])
    print('Merges:', stats['merges'])
    print('Zero slots:', stats['zero_slots'])
    print('Floor slots:', stats['floor_slot_count'])
    print('Optimization:', json.dumps(stats['optimization']['by_store'], ensure_ascii=False), 'total saved:', stats['optimization']['saved_labor_cost'])


if __name__ == '__main__':
    main()
