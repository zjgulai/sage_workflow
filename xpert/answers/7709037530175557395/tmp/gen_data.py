#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7709037530175557395 · 转化率优化工作流/分析用户转化漏斗（P1 meta_hit=true）

场景：棉朵BloomBaby官方商城增长分析组，报告日2025-12-15。
2025-11注册新客 cohort 月度诊断：注册→激活→浏览→加购→首单支付，
按注册周 cohort、渠道、设备、券干预/对照分层，分解券干预效果，
并输出 T+0/1/3/7/14 首单转化周期、月度趋势、环节流失归因与边界判例。

生成 attachments(5份xlsx) + deliverables(1份xlsx) + tmp/stats.json。
所有关键数字由本脚本重算并在写盘前断言勾稽。
"""
import json
import math
import os
import sys
from collections import defaultdict

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

REPORT_DATE = '2025-12-15'
MONTH_LABEL = '2025-11'
OBS_WINDOW = '注册窗口2025-11-01~11-30；转化观察至2025-12-14（T+14闭合）'
CURRENCY = 'CNY'

# ============ 1. cohort、渠道、设备与券干预输入参数 ============
# 周 cohort 注册量为本题输入底账；W5 仅2天但观察窗已闭合。
WEEKS = {
    'W1': dict(label='11-01~11-07', days=7, registrations=8600,
               shares={'paid': 0.34, 'organic': 0.26, 'kol': 0.24, 'offline': 0.16},
               note='双11预热启动'),
    'W2': dict(label='11-08~11-14', days=7, registrations=9400,
               shares={'paid': 0.35, 'organic': 0.25, 'kol': 0.24, 'offline': 0.16},
               note='双11主波段'),
    'W3': dict(label='11-15~11-21', days=7, registrations=9000,
               shares={'paid': 0.33, 'organic': 0.27, 'kol': 0.24, 'offline': 0.16},
               note='双11返场'),
    'W4': dict(label='11-22~11-28', days=7, registrations=12800,
               shares={'paid': 0.40, 'organic': 0.22, 'kol': 0.24, 'offline': 0.14},
               note='黑五预热+付费扩量'),
    'W5': dict(label='11-29~11-30', days=2, registrations=5200,
               shares={'paid': 0.32, 'organic': 0.25, 'kol': 0.28, 'offline': 0.15},
               note='黑五周末短 cohort'),
}
CHANNEL_NAMES = {'paid': '付费投放', 'organic': '自然流量', 'kol': '达人直播', 'offline': '门店扫码'}
DEVICE_NAMES = {'app': '官方App', 'mini': '微信小程序', 'web': 'PC网页'}
GROUP_NAMES = {'coupon': '干预组', 'control': '对照组'}

# 渠道×设备注册结构。付费/达人更偏移动端，门店扫码更偏小程序。
DEVICE_SHARES = {
    'paid': {'app': 0.60, 'mini': 0.30, 'web': 0.10},
    'organic': {'app': 0.45, 'mini': 0.35, 'web': 0.20},
    'kol': {'app': 0.55, 'mini': 0.35, 'web': 0.10},
    'offline': {'app': 0.35, 'mini': 0.50, 'web': 0.15},
}

# 条件转化概率输入：激活率、激活后浏览率、浏览后加购率、加购后支付率。
BASE_RATES = {
    'paid': (0.70, 0.84, 0.34, 0.58),
    'organic': (0.72, 0.87, 0.38, 0.64),
    'kol': (0.68, 0.86, 0.42, 0.62),
    'offline': (0.76, 0.83, 0.40, 0.66),
}
DEVICE_ADJ = {
    'app': (0.04, 0.00, 0.01, 0.01),
    'mini': (0.00, 0.00, 0.00, 0.00),
    'web': (-0.06, 0.00, -0.02, -0.03),
}
WEEK_ADJ = {
    'W1': (0.00, 0.00, 0.00, 0.00),
    'W2': (0.01, 0.00, 0.00, 0.00),
    'W3': (0.00, 0.00, -0.01, 0.00),
    'W4': (-0.04, 0.00, -0.02, -0.03),
    'W5': (0.02, 0.00, 0.03, 0.02),
}
GROUP_ADJ = {
    'coupon': (0.03, 0.00, 0.03, 0.06),
    'control': (0.00, 0.00, 0.00, 0.00),
}

FUNNEL_NAMES = ['注册成功', '完成激活', '浏览商品', '加入购物车', '首单支付']
STAGE_NAMES = ['注册→激活', '激活→浏览', '浏览→加购', '加购→首单支付']


def round_half_up(x):
    return int(math.floor(x + 0.5))


def allocate_exact(total, weights):
    """按权重整数分摊，最大余数法保证合计=total。weights 为有序 dict。"""
    keys = list(weights.keys())
    raw = [total * weights[k] for k in keys]
    ints = [int(math.floor(x)) for x in raw]
    rem = total - sum(ints)
    order = sorted(range(len(keys)), key=lambda i: raw[i] - ints[i], reverse=True)
    for i in order[:rem]:
        ints[i] += 1
    out = dict(zip(keys, ints))
    assert sum(out.values()) == total
    return out


def pct(x, digits=1):
    return f'{x * 100:.{digits}f}%'


def pp(x, digits=1):
    sign = '+' if x >= 0 else ''
    return f'{sign}{x * 100:.{digits}f}pp'


def money(x, digits=0):
    return '¥' + format(round(x, digits), ',.%df' % digits if digits else ',.0f').replace(',', ',')


def fmt_int(n):
    return format(int(round(n)), ',')


def fmt_money0(x):
    return '¥' + format(round(x), ',.0f')


def fmt_money2(x):
    return '¥' + format(round(x, 2), ',.2f')


# ============ 2. 生成11月 cohort×渠道×设备×干预组明细 ============
rows = []
for week, cfg in WEEKS.items():
    channel_alloc = allocate_exact(cfg['registrations'], cfg['shares'])
    for channel, channel_n in channel_alloc.items():
        device_alloc = allocate_exact(channel_n, DEVICE_SHARES[channel])
        for device, cell_n in device_alloc.items():
            coupon_n = round_half_up(cell_n * 0.80)
            for group, group_n in [('coupon', coupon_n), ('control', cell_n - coupon_n)]:
                probs = []
                for j in range(4):
                    p = (BASE_RATES[channel][j] + DEVICE_ADJ[device][j]
                         + WEEK_ADJ[week][j] + GROUP_ADJ[group][j])
                    probs.append(max(0.01, min(0.99, p)))
                counts = [group_n]
                for p in probs:
                    counts.append(round_half_up(counts[-1] * p))
                assert counts[0] >= counts[1] >= counts[2] >= counts[3] >= counts[4] >= 0
                rows.append(dict(
                    cohort=week, cohort_label=cfg['label'], channel=channel, device=device, group=group,
                    f0=counts[0], f1=counts[1], f2=counts[2], f3=counts[3], f4=counts[4],
                    p_activation=probs[0], p_browse=probs[1], p_add=probs[2], p_pay=probs[3],
                ))
assert len(rows) == 120  # 5周×4渠道×3设备×2组
assert sum(r['f0'] for r in rows) == sum(cfg['registrations'] for cfg in WEEKS.values()) == 45000


def empty_counts():
    return dict(f0=0, f1=0, f2=0, f3=0, f4=0)


def add_counts(acc, row):
    for k in ['f0', 'f1', 'f2', 'f3', 'f4']:
        acc[k] += row[k]
    return acc


def aggregate_by(key):
    out = {}
    for r in rows:
        k = r[key]
        out.setdefault(k, empty_counts())
        add_counts(out[k], r)
    return out


def rates(c):
    return dict(
        activation=c['f1'] / c['f0'],
        browse=c['f2'] / c['f1'],
        add=c['f3'] / c['f2'],
        pay=c['f4'] / c['f3'],
        overall=c['f4'] / c['f0'],
    )


def stage_losses(c):
    return [c['f0'] - c['f1'], c['f1'] - c['f2'], c['f2'] - c['f3'], c['f3'] - c['f4']]


TOTAL = empty_counts()
for r in rows:
    add_counts(TOTAL, r)
TOTAL_RATES = rates(TOTAL)
TOTAL_LOSS = stage_losses(TOTAL)
NON_CONVERTED = TOTAL['f0'] - TOTAL['f4']

BY_WEEK = aggregate_by('cohort')
BY_CHANNEL = aggregate_by('channel')
BY_DEVICE = aggregate_by('device')
BY_GROUP = aggregate_by('group')

# 核对三维汇总均回到同一总账。
for dim in [BY_WEEK, BY_CHANNEL, BY_DEVICE, BY_GROUP]:
    assert all(sum(v[k] for v in dim.values()) == TOTAL[k] for k in TOTAL)

# ============ 3. 10月对照与月度趋势 ============
# 10月为首个券干预月，按70%/30%分层；数据为同一T+14完整观察口径。
OCT_COUPON = dict(f0=29820, f1=20874, f2=17742, f3=6564, f4=4202)
OCT_CONTROL = dict(f0=12780, f1=8562, f2=7105, f3=2416, f4=1425)
OCT_TOTAL = {k: OCT_COUPON[k] + OCT_CONTROL[k] for k in OCT_COUPON}
OCT_TOTAL_RATES = rates(OCT_TOTAL)
OCT_COUPON_RATES = rates(OCT_COUPON)
OCT_CONTROL_RATES = rates(OCT_CONTROL)
assert OCT_TOTAL['f0'] == 42600 and OCT_TOTAL['f4'] == 5627

MONTHLY_BASE = [
    dict(month='2025-06', f0=38200, f1=27200, f2=22950, f3=8150, f4=4970, coupon_share=None, note='常规运营'),
    dict(month='2025-07', f0=39600, f1=28100, f2=23800, f3=8580, f4=5270, coupon_share=None, note='暑期纸尿裤峰值'),
    dict(month='2025-08', f0=41300, f1=29400, f2=24900, f3=8950, f4=5520, coupon_share=None, note='开学季预热'),
    dict(month='2025-09', f0=40800, f1=28950, f2=24500, f3=8680, f4=5330, coupon_share=None, note='常规运营'),
    dict(month='2025-10', **OCT_TOTAL, coupon_share=OCT_COUPON['f0'] / OCT_TOTAL['f0'], note='券干预70%首发'),
]
NOV_SHARE = BY_GROUP['coupon']['f0'] / TOTAL['f0']
MONTHLY = MONTHLY_BASE + [dict(month='2025-11', **TOTAL, coupon_share=NOV_SHARE, note='券干预80%+黑五')]
for m in MONTHLY:
    assert m['f0'] >= m['f1'] >= m['f2'] >= m['f3'] >= m['f4']

# 月度总转化率变化分解：覆盖率效应 + 干预组内变化 + 对照组内变化。
NOV_COUPON_RATES = rates(BY_GROUP['coupon'])
NOV_CONTROL_RATES = rates(BY_GROUP['control'])
oct_share = OCT_COUPON['f0'] / OCT_TOTAL['f0']
nov_share = NOV_SHARE
coverage_effect = (nov_share - oct_share) * (OCT_COUPON_RATES['overall'] - OCT_CONTROL_RATES['overall'])
within_coupon_effect = nov_share * (NOV_COUPON_RATES['overall'] - OCT_COUPON_RATES['overall'])
within_control_effect = (1 - nov_share) * (NOV_CONTROL_RATES['overall'] - OCT_CONTROL_RATES['overall'])
mom_diff = TOTAL_RATES['overall'] - OCT_TOTAL_RATES['overall']
assert abs((coverage_effect + within_coupon_effect + within_control_effect) - mom_diff) < 1e-10

# ============ 4. 券干预效果、显著性与前向替换分解 ============
ct = BY_GROUP['coupon']
cc = BY_GROUP['control']
rt = rates(ct)
rc = rates(cc)
diff_overall = rt['overall'] - rc['overall']
# 双比例z检验：检验用 pooled SE；置信区间用 unpooled SE。
p_pool = (ct['f4'] + cc['f4']) / (ct['f0'] + cc['f0'])
se_pool = math.sqrt(p_pool * (1 - p_pool) * (1 / ct['f0'] + 1 / cc['f0']))
z_pooled = diff_overall / se_pool
p_value = math.erfc(z_pooled / math.sqrt(2))
se_unpool = math.sqrt(rt['overall'] * (1 - rt['overall']) / ct['f0']
                      + rc['overall'] * (1 - rc['overall']) / cc['f0'])
ci_low = diff_overall - 1.96 * se_unpool
ci_high = diff_overall + 1.96 * se_unpool
incremental_orders_control_scale = cc['f0'] * diff_overall

# 前向替换分解：按漏斗顺序逐段替换对照组条件转化率，四项贡献精确相加为整体差。
T = [rt['activation'], rt['browse'], rt['add'], rt['pay']]
C = [rc['activation'], rc['browse'], rc['add'], rc['pay']]
stage_effect_rates = [
    (T[0] - C[0]) * C[1] * C[2] * C[3],
    T[0] * (T[1] - C[1]) * C[2] * C[3],
    T[0] * T[1] * (T[2] - C[2]) * C[3],
    T[0] * T[1] * T[2] * (T[3] - C[3]),
]
assert abs(sum(stage_effect_rates) - diff_overall) < 1e-10
stage_effect_share = [x / diff_overall for x in stage_effect_rates]

# ============ 5. T+0/1/3/7/14 转化周期分布 ============
# 增量桶：T+0、T+1新增、T+2~3、T+4~7、T+8~14；累计T+14必须等于f4。
CYCLE_WEIGHTS = {
    'coupon': {'T+0': 0.34, 'T+1新增': 0.18, 'T+2~3': 0.20, 'T+4~7': 0.18, 'T+8~14': 0.10},
    'control': {'T+0': 0.25, 'T+1新增': 0.14, 'T+2~3': 0.20, 'T+4~7': 0.21, 'T+8~14': 0.20},
}
cycle_rows = []
for week in WEEKS:
    for group in ['coupon', 'control']:
        subset = [r for r in rows if r['cohort'] == week and r['group'] == group]
        c = empty_counts()
        for r in subset:
            add_counts(c, r)
        alloc = allocate_exact(c['f4'], CYCLE_WEIGHTS[group])
        inc = [alloc['T+0'], alloc['T+1新增'], alloc['T+2~3'], alloc['T+4~7'], alloc['T+8~14']]
        cum = [sum(inc[:i + 1]) for i in range(5)]
        assert cum[-1] == c['f4']
        cycle_rows.append(dict(cohort=week, group=group, f4=c['f4'], inc=inc, cum=cum))

cycle_group = {}
for group in ['coupon', 'control']:
    inc = [sum(r['inc'][i] for r in cycle_rows if r['group'] == group) for i in range(5)]
    cum = [sum(inc[:i + 1]) for i in range(5)]
    cycle_group[group] = dict(inc=inc, cum=cum, total=sum(inc))
    assert cycle_group[group]['total'] == BY_GROUP[group]['f4']
cycle_all_inc = [sum(r['inc'][i] for r in cycle_rows) for i in range(5)]
cycle_all_cum = [sum(cycle_all_inc[:i + 1]) for i in range(5)]
assert cycle_all_cum[-1] == TOTAL['f4']

# ============ 6. 券核销与经济性 ============
REDEEM_RATES = {'W1': 0.72, 'W2': 0.74, 'W3': 0.73, 'W4': 0.78, 'W5': 0.81}
redeem_rows = []
for r in cycle_rows:
    if r['group'] != 'coupon':
        continue
    redeemed = round_half_up(r['f4'] * REDEEM_RATES[r['cohort']])
    redeem_rows.append(dict(cohort=r['cohort'], coupon_orders=r['f4'], redeemed=redeemed,
                            unredeemed_orders=r['f4'] - redeemed,
                            redeem_rate=redeemed / r['f4']))
COUPON_ORDERS = sum(r['coupon_orders'] for r in redeem_rows)
REDEEMED = sum(r['redeemed'] for r in redeem_rows)
UNREDEEMED_COUPON_ORDERS = COUPON_ORDERS - REDEEMED
assert COUPON_ORDERS == ct['f4']
COUPON_FACE = 30.0
COUPON_THRESHOLD = 199.0
COUPON_COST = REDEEMED * COUPON_FACE
AOV_COUPON_GROSS = 227.60
AOV_CONTROL_GROSS = 186.40
CONTRIBUTION_MARGIN_RATE = 0.38
GROSS_COUPON = ct['f4'] * AOV_COUPON_GROSS
GROSS_CONTROL = cc['f4'] * AOV_CONTROL_GROSS
NET_COUPON = GROSS_COUPON - COUPON_COST
CONTRIBUTION_COUPON = GROSS_COUPON * CONTRIBUTION_MARGIN_RATE - COUPON_COST
CONTRIBUTION_CONTROL = GROSS_CONTROL * CONTRIBUTION_MARGIN_RATE
PER_REG_CONTRIB_COUPON = CONTRIBUTION_COUPON / ct['f0']
PER_REG_CONTRIB_CONTROL = CONTRIBUTION_CONTROL / cc['f0']
INCR_CONTRIB_PER_TREATED_REG = PER_REG_CONTRIB_COUPON - PER_REG_CONTRIB_CONTROL
INCR_CONTRIB_TREATED_SCALE = INCR_CONTRIB_PER_TREATED_REG * ct['f0']
COUPON_COST_PER_INCREMENTAL_ORDER = COUPON_COST / incremental_orders_control_scale
COUPON_INCR_ROI = INCR_CONTRIB_TREATED_SCALE / COUPON_COST

# ============ 7. 环节流失归因输入 ============
LOSS_REASONS = {
    'F0→F1': dict(sample=2400, reasons=[
        ('注册后未形成有效回访', 32), ('宝宝档案/偏好填写中断', 21),
        ('无明确购买需求先观望', 18), ('新手引导触达未打开', 15), ('其他', 14)]),
    'F1→F2': dict(sample=2200, reasons=[
        ('搜索/分类找不到目标商品', 27), ('推荐内容与宝宝月龄不匹配', 22),
        ('价格预期不符', 19), ('页面加载或跳转失败', 14), ('其他', 18)]),
    'F2→F3': dict(sample=3000, reasons=[
        ('价格/券门槛未达预期', 28), ('评价与成分安全顾虑', 22),
        ('规格尺码不确定', 18), ('缺货或配送时效不满足', 14), ('其他', 18)]),
    'F3→F4': dict(sample=1800, reasons=[
        ('支付失败或支付方式不适配', 31), ('临支付改主意/继续比价', 24),
        ('运费或配送时效顾虑', 18), ('地址/发票填写摩擦', 12), ('其他', 15)]),
}
for v in LOSS_REASONS.values():
    assert sum(x[1] for x in v['reasons']) == 100
LOSS_STAGE_KEYS = ['F0→F1', 'F1→F2', 'F2→F3', 'F3→F4']

# ============ 8. KPI、瓶颈与优化动作敏感性 ============
KPI_THRESHOLDS = dict(activation=0.75, browse=0.85, add=0.42, pay=0.65, overall=0.16)
KPI_ROWS = []
for key, label in [('activation', '注册→激活'), ('browse', '激活→浏览'), ('add', '浏览→加购'),
                   ('pay', '加购→首单支付'), ('overall', '注册→首单支付T+14')]:
    val = TOTAL_RATES[key]
    threshold = KPI_THRESHOLDS[key]
    KPI_ROWS.append(dict(metric=label, value=val, threshold=threshold, ok=val >= threshold,
                         gap=val - threshold))

cohort_diagnosis = []
for week in WEEKS:
    c = BY_WEEK[week]
    rr = rates(c)
    cohort_diagnosis.append(dict(
        cohort=week, counts=c, rates=rr,
        activation_gap=rr['activation'] - TOTAL_RATES['activation'],
        add_gap=rr['add'] - TOTAL_RATES['add'],
        pay_gap=rr['pay'] - TOTAL_RATES['pay'],
        overall_gap=rr['overall'] - TOTAL_RATES['overall'],
        severe=(rr['activation'] - TOTAL_RATES['activation'] <= -0.04
                or rr['overall'] - TOTAL_RATES['overall'] <= -0.02),
    ))
# W4必须是负向主 cohort，W5必须是正向短 cohort。
w4 = next(x for x in cohort_diagnosis if x['cohort'] == 'W4')
w5 = next(x for x in cohort_diagnosis if x['cohort'] == 'W5')
assert w4['severe'] and w4['overall_gap'] < -0.02
assert w5['overall_gap'] > 0.025

activation_plus_1pp_orders = TOTAL['f0'] * 0.01 * TOTAL_RATES['browse'] * TOTAL_RATES['add'] * TOTAL_RATES['pay']
add_plus_1pp_orders = TOTAL['f0'] * TOTAL_RATES['activation'] * TOTAL_RATES['browse'] * 0.01 * TOTAL_RATES['pay']

# ============ 9. 边界判例与数据质量 ============
EXCLUSIONS = [
    ('B-01', '重复注册', 618, '同手机号/设备/支付账号去重，仅保留首个有效注册', '不计入F0'),
    ('B-02', '员工与测试账号', 74, '员工号段、测试设备与内部域名注册', '不计入F0'),
    ('B-03', '风控拦截', 236, '批量注册/模拟器/验证码异常', '不计入F0'),
    ('B-04', '监护资料不完整', 42, '年龄或监护人授权资料不完整', '不计入F0'),
    ('B-05', '线下POS导入不可链接', 89, '无法回连注册设备与线上行为', '不计入漏斗，仅列数据质量清单'),
]
EXCLUDED_TOTAL = sum(x[2] for x in EXCLUSIONS)
RAW_REGISTRATIONS = TOTAL['f0'] + EXCLUDED_TOTAL
CONTROL_LEAKAGE = 31
late_coupon_orders = cycle_group['coupon']['inc'][4]
BOUNDARY_CASES = EXCLUSIONS + [
    ('B-06', '对照组污染', CONTROL_LEAKAGE, '对照组用户因客服补偿获得等值权益', '按ITT仍归对照组；在敏感性说明中披露'),
    ('B-07', 'W5短 cohort', BY_WEEK['W5']['f0'], '11-29~11-30仅2天但T+14观察至12-14已闭合', '纳入月度 cohort，不与完整周直接比规模'),
    ('B-08', '跨月首单归属', BY_WEEK['W5']['f4'], '11月末注册订单可发生在12月', '按注册 cohort 归属11月，不按支付月重归类'),
    ('B-09', '券到期后转化', late_coupon_orders, '干预组T+8~14首单已超过7天券有效期', '计干预组ITT转化，但不计券核销'),
    ('B-10', '干预组未核销首单', UNREDEEMED_COUPON_ORDERS, '未达门槛/券过期/使用平台活动价', '计首单转化，不计券成本'),
]
assert RAW_REGISTRATIONS == 46059
assert EXCLUDED_TOTAL == 1059
assert late_coupon_orders == cycle_group['coupon']['inc'][4]

# ============ 10. 关键数字断言（写盘前硬门禁） ============
assert TOTAL == dict(f0=45000, f1=33244, f2=28276, f3=11367, f4=7556)
assert [round(TOTAL_RATES[k], 4) for k in ['activation', 'browse', 'add', 'pay', 'overall']] == [0.7388, 0.8506, 0.4020, 0.6647, 0.1679]
assert (ct['f0'], ct['f4']) == (36005, 6286)
assert (cc['f0'], cc['f4']) == (8995, 1270)
assert round(diff_overall, 5) == 0.03340
assert round(z_pooled, 3) == 7.580
assert round(ci_low * 100, 2) == 2.52 and round(ci_high * 100, 2) == 4.16
assert [round(x * 100, 1) for x in stage_effect_share] == [17.7, 0.2, 35.4, 46.7]
assert cycle_group['coupon']['cum'] == [2138, 3270, 4526, 5657, 6286]
assert cycle_group['control']['cum'] == [318, 496, 751, 1016, 1270]
assert cycle_all_cum == [2456, 3766, 5277, 6673, 7556]
assert REDEEMED == 4737 and round_half_up(COUPON_COST) == 142110
assert w4['counts']['f0'] == 12800 and round(w4['rates']['overall'] * 100, 2) == 14.68
assert w5['counts']['f0'] == 5200 and round(w5['rates']['overall'] * 100, 2) == 19.67
assert abs(mom_diff - 0.03582190923317685) < 1e-12
assert round(activation_plus_1pp_orders) == 102
assert round(add_plus_1pp_orders) == 188

print('== 11月总漏斗 ==')
print(TOTAL, {k: round(v * 100, 2) for k, v in TOTAL_RATES.items()}, 'loss', TOTAL_LOSS)
print('干预/对照:', ct['f0'], ct['f4'], cc['f0'], cc['f4'], 'diff_pp', diff_overall * 100)
print('z/p/CIpp:', z_pooled, p_value, ci_low * 100, ci_high * 100)
print('effect pp/share:', [x * 100 for x in stage_effect_rates], [x * 100 for x in stage_effect_share])
print('cycle all cum:', cycle_all_cum, 'coupon cum:', cycle_group['coupon']['cum'])
print('coupon cost/redeemed/roi:', COUPON_COST, REDEEMED, COUPON_INCR_ROI)

# ============ 11. 附件01 新客漏斗口径与诊断规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '口径规则'
write_title(ws, '棉朵BloomBaby · 附件01 新客漏斗口径与诊断规则（NF-001~012）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容', '本报告参数']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rule_rows = [
    ('NF-001', '漏斗定义', '新客漏斗为严格嵌套五级：F0注册成功→F1完成激活→F2浏览商品→F3加入购物车→F4首单支付；F(i+1)必须是F(i)子集。F1激活=注册后14天内完成宝宝生日/孕期阶段/月龄偏好至少一项；F2=激活后14天内浏览至少1个商品详情页；F4=注册后T+14内首单支付成功。', '5级/严格嵌套'),
    ('NF-002', '分母与CVR', '环节CVR=下一环节人数÷上一环节人数；整体CVR=F4÷F0；不得全部用F0作分母。', '4个环节CVR+整体CVR'),
    ('NF-003', 'cohort定义', '按注册自然周分层：W1=11-01~07、W2=11-08~14、W3=11-15~21、W4=11-22~28、W5=11-29~30；W5为短 cohort，只比较效率不比较规模。', '5个cohort'),
    ('NF-004', '观察窗', '报告日2025-12-15；所有11月注册用户观察至2025-12-14，最晚注册11-30也完成T+14观察，无右截断。跨月支付按注册 cohort 归属11月。', 'T+14闭合'),
    ('NF-005', '归因维度', '渠道按注册前最后一次可识别触点归因：付费投放/自然流量/达人直播/门店扫码；设备按注册设备归因：官方App/微信小程序/PC网页。', '4渠道×3设备'),
    ('NF-006', '券干预分配', '合格新客在注册时按cohort×渠道×设备分层随机分配：干预组80%获¥30满¥199新客券（7天有效，T+1/T+5提醒），对照组20%不发新客券但可参加公开活动；分析采用ITT口径。', '80%/20%'),
    ('NF-007', '转化周期', 'T+0=注册后0~24h；T+1=0~48h累计；T+3=0~96h累计；T+7=0~192h累计；T+14=0~360h累计。增量桶合计必须等于T+14首单数。', 'T+0/1/3/7/14'),
    ('NF-008', '干预效果检验', '组间整体CVR差使用双比例z检验；95%CI使用非合并标准误；显著性阈值p<0.05。', 'z检验+95%CI'),
    ('NF-009', '效果分解', '券干预效果用前向替换法分解：从对照组条件CVR出发，按激活→浏览→加购→支付顺序逐段替换为干预组CVR；四项贡献之和精确等于整体CVR差。', '前向替换'),
    ('NF-010', '异常与瓶颈阈值', 'KPI阈值：激活≥75%、浏览≥85%、加购≥42%、支付≥65%、整体≥16%。cohort环节率低于月均值≥2pp为关注、≥4pp为严重；同时参考绝对流失规模。', '红黄绿灯'),
    ('NF-011', '月度对比分解', '月环比整体CVR差=券覆盖率效应+干预组内变化+对照组内变化；该分解是结构分解，不把全部月度变化解释为券因果。', '三因素精确分解'),
    ('NF-012', '边界与剔除', '重复注册、员工测试、风控拦截、监护资料不完整、线下不可链接记录不计入F0；对照组污染按ITT保留；所有边界判例须在报告披露。', 'B-01~10'),
]
for r in rule_rows:
    ws.append(list(r))
autowidth(ws, [10, 18, 110, 22]); wrap_all(ws, 3)

ws = wb.create_sheet('KPI阈值')
ws.append(['指标', '绿灯阈值', '关注阈值', '严重阈值', '说明']); style_header(ws, 1, 5)
for r in [
    ('注册→激活', '≥75%', '低于月均值≥2pp', '低于月均值≥4pp', '激活是首单前必要动作'),
    ('激活→浏览', '≥85%', '低于月均值≥2pp', '低于月均值≥4pp', '浏览率通常较稳定'),
    ('浏览→加购', '≥42%', '低于月均值≥2pp', '低于月均值≥4pp', '商品决策效率核心指标'),
    ('加购→首单支付', '≥65%', '低于月均值≥2pp', '低于月均值≥4pp', '受券、库存、支付摩擦影响'),
    ('注册→首单T+14', '≥16%', '环比下降≥2pp', '环比下降≥4pp', '月度经营管理指标'),
]:
    ws.append(list(r))
autowidth(ws, [18, 14, 22, 22, 50]); wrap_all(ws, 2)

ws = wb.create_sheet('字段字典')
ws.append(['字段', '定义', '权威来源']); style_header(ws, 1, 3)
for r in [
    ('F0注册成功', '完成手机号/邮箱注册且通过去重与风控的有效新客人数', '附件02分组明细'),
    ('F1完成激活', '注册后14天内完成宝宝生日/孕期阶段/月龄偏好至少一项', '附件02分组明细'),
    ('F2浏览商品', '完成激活后14天内浏览至少1个商品详情页', '附件02分组明细'),
    ('F3加入购物车', '完成浏览后14天内至少加购1件商品', '附件02分组明细'),
    ('F4首单支付', '注册后T+14内首笔订单支付成功，按注册cohort归属', '附件02/03'),
    ('干预组', '注册时随机分到新客券组，无论是否核销均按ITT计入', '附件04'),
    ('对照组', '注册时随机分到holdout，不发新客券；污染样本不重分组', '附件04'),
]:
    ws.append(list(r))
autowidth(ws, [18, 85, 22]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件01_新客漏斗口径与诊断规则.xlsx'))
print('att01 done')

# ============ 12. 附件02 11月新客漏斗分组明细 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '分组明细120行'
write_title(ws, '棉朵BloomBaby · 附件02 2025-11新客漏斗分组明细（cohort×渠道×设备×干预，120行）', 13)
ws.append([])
hdr = ['cohort', '注册周', '渠道', '设备', '组别', 'F0注册', 'F1激活', 'F2浏览', 'F3加购', 'F4首单支付',
       '注册→激活', '激活→浏览', '浏览→加购']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in rows:
    ws.append([r['cohort'], r['cohort_label'], CHANNEL_NAMES[r['channel']], DEVICE_NAMES[r['device']], GROUP_NAMES[r['group']],
               r['f0'], r['f1'], r['f2'], r['f3'], r['f4'], pct(r['f1'] / r['f0']), pct(r['f2'] / r['f1']), pct(r['f3'] / r['f2'])])
autowidth(ws, [8, 14, 12, 12, 10, 10, 10, 10, 10, 13, 11, 11, 11]); wrap_all(ws, 3)


def write_summary_sheet(wb, title, data, name_map=None):
    ws = wb.create_sheet(title)
    hdr = ['维度', 'F0注册', 'F1激活', 'F2浏览', 'F3加购', 'F4首单支付', '激活率', '浏览率', '加购率', '支付率', '整体T+14']
    ws.append(hdr); style_header(ws, 1, len(hdr))
    for k in sorted(data):
        c = data[k]; rr = rates(c); label = name_map.get(k, k) if name_map else k
        ws.append([label, c['f0'], c['f1'], c['f2'], c['f3'], c['f4'], pct(rr['activation']), pct(rr['browse']), pct(rr['add']), pct(rr['pay']), pct(rr['overall'])])
    autowidth(ws, [16, 10, 10, 10, 10, 13, 10, 10, 10, 10, 12]); wrap_all(ws, 2)
    return ws

write_summary_sheet(wb, 'cohort汇总', BY_WEEK)
write_summary_sheet(wb, '渠道汇总', BY_CHANNEL, CHANNEL_NAMES)
write_summary_sheet(wb, '设备汇总', BY_DEVICE, DEVICE_NAMES)
write_summary_sheet(wb, '干预组汇总', BY_GROUP, GROUP_NAMES)

ws = wb.create_sheet('勾稽校验')
ws.append(['校验项', '结果', '说明']); style_header(ws, 1, 3)
for r in [
    ('明细行数', '120行', '5周×4渠道×3设备×2组'),
    ('总注册勾稽', fmt_int(TOTAL['f0']), 'cohort/渠道/设备/干预四种汇总均等于45,000'),
    ('嵌套勾稽', '通过', '每一行均满足F0≥F1≥F2≥F3≥F4'),
    ('整体CVR', pct(TOTAL_RATES['overall'], 2), '7,556÷45,000=16.79%'),
]:
    ws.append(list(r))
autowidth(ws, [18, 18, 70]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件02_11月新客漏斗分组明细.xlsx'))
print('att02 done')

# ============ 13. 附件03 首单转化周期分布 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = 'cohort周期分布'
write_title(ws, '棉朵BloomBaby · 附件03 首单转化周期分布（T+0/1/3/7/14，按cohort×组别）', 14)
ws.append([])
hdr = ['cohort', '组别', 'T+14首单数', 'T+0新增', 'T+1新增', 'T+2~3新增', 'T+4~7新增', 'T+8~14新增',
       '累计T+0', '累计T+1', '累计T+3', '累计T+7', '累计T+14', 'T+7占比']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in cycle_rows:
    ws.append([r['cohort'], GROUP_NAMES[r['group']], r['f4'], *r['inc'], *r['cum'], pct(r['cum'][3] / r['f4'])])
autowidth(ws, [8, 10, 12, 10, 10, 11, 11, 12, 10, 10, 10, 10, 11, 10]); wrap_all(ws, 3)

ws = wb.create_sheet('组别汇总')
ws.append(['组别', 'T+0累计占比', 'T+1累计占比', 'T+3累计占比', 'T+7累计占比', 'T+14累计占比', 'T+8~14尾段占比']); style_header(ws, 1, 7)
for group in ['coupon', 'control']:
    cg = cycle_group[group]
    ws.append([GROUP_NAMES[group], *[pct(x / cg['total']) for x in cg['cum']], pct(cg['inc'][4] / cg['total'])])
ws.append(['全量', *[pct(x / TOTAL['f4']) for x in cycle_all_cum], pct(cycle_all_inc[4] / TOTAL['f4'])])
autowidth(ws, [12, 13, 13, 13, 13, 14, 16]); wrap_all(ws, 2)

ws = wb.create_sheet('环节流失归因样本')
write_title(ws, '环节流失归因样本（行为标签+退出调研合并编码；占比为样本内占比）', 7)
ws.append([])
hdr = ['环节', '环节流失人数', '样本量', '样本覆盖率', '原因排序', '样本内占比', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for idx, key in enumerate(LOSS_STAGE_KEYS):
    loss = TOTAL_LOSS[idx]
    info = LOSS_REASONS[key]
    for rank, (reason, share) in enumerate(info['reasons'], 1):
        ws.append([key, loss if rank == 1 else '', info['sample'] if rank == 1 else '',
                   pct(info['sample'] / loss) if rank == 1 else '', rank, f'{share}%', reason])
autowidth(ws, [10, 13, 10, 12, 9, 11, 42]); wrap_all(ws, 4)
wb.save(os.path.join(ATT, '附件03_首单转化周期分布.xlsx'))
print('att03 done')

# ============ 14. 附件04 新客券干预与对照数据 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '干预效果总览'
write_title(ws, '棉朵BloomBaby · 附件04 新客券干预与对照数据（ITT，¥30满¥199，7天有效）', 12)
ws.append([])
hdr = ['组别', 'F0注册', 'F1激活', 'F2浏览', 'F3加购', 'F4首单支付', '激活率', '浏览率', '加购率', '支付率', '整体T+14', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for group in ['coupon', 'control']:
    c = BY_GROUP[group]; rr = rates(c)
    note = '获¥30满¥199新客券+T+1/T+5提醒' if group == 'coupon' else 'holdout不发新客券，可参加公开活动'
    ws.append([GROUP_NAMES[group], c['f0'], c['f1'], c['f2'], c['f3'], c['f4'],
               pct(rr['activation'], 2), pct(rr['browse'], 2), pct(rr['add'], 2), pct(rr['pay'], 2), pct(rr['overall'], 2), note])
ws.append(['差异(干预-对照)', ct['f0'] - cc['f0'], '', '', '', ct['f4'] - cc['f4'],
           pp(rt['activation'] - rc['activation'], 2), pp(rt['browse'] - rc['browse'], 2),
           pp(rt['add'] - rc['add'], 2), pp(rt['pay'] - rc['pay'], 2), pp(diff_overall, 2), '率差为百分点'])
autowidth(ws, [14, 10, 10, 10, 10, 13, 10, 10, 10, 10, 12, 42]); wrap_all(ws, 3)

ws = wb.create_sheet('效果检验与分解')
ws.append(['项目', '数值', '口径/公式']); style_header(ws, 1, 3)
for r in [
    ('整体CVR差', pp(diff_overall, 2), '干预组17.46%-对照组14.12%'),
    ('双比例z统计量', round(z_pooled, 3), 'pooled SE双侧检验'),
    ('p值', '<0.001', '精确值%.3e' % p_value),
    ('95%CI', f'{ci_low * 100:.2f}pp ~ {ci_high * 100:.2f}pp', '非合并SE，率差±1.96SE'),
    ('对照组规模折算增量首单', round(incremental_orders_control_scale, 1), '对照组F0×整体CVR差'),
    ('激活环节贡献', pp(stage_effect_rates[0], 2) + f'（占{stage_effect_share[0] * 100:.1f}%）', '(T激活-C激活)×C浏览×C加购×C支付'),
    ('浏览环节贡献', pp(stage_effect_rates[1], 2) + f'（占{stage_effect_share[1] * 100:.1f}%）', 'T激活×(T浏览-C浏览)×C加购×C支付'),
    ('加购环节贡献', pp(stage_effect_rates[2], 2) + f'（占{stage_effect_share[2] * 100:.1f}%）', 'T激活×T浏览×(T加购-C加购)×C支付'),
    ('支付环节贡献', pp(stage_effect_rates[3], 2) + f'（占{stage_effect_share[3] * 100:.1f}%）', 'T激活×T浏览×T加购×(T支付-C支付)'),
]:
    ws.append(list(r))
autowidth(ws, [24, 30, 70]); wrap_all(ws, 2)

ws = wb.create_sheet('券核销与经济测算')
ws.append(['cohort', '干预组首单数', '券核销订单', '未核销首单', '首单核销率', '券成本']); style_header(ws, 1, 6)
for r in redeem_rows:
    ws.append([r['cohort'], r['coupon_orders'], r['redeemed'], r['unredeemed_orders'], pct(r['redeem_rate']), r['redeemed'] * COUPON_FACE])
ws.append(['合计', COUPON_ORDERS, REDEEMED, UNREDEEMED_COUPON_ORDERS, pct(REDEEMED / COUPON_ORDERS), COUPON_COST])
autowidth(ws, [10, 14, 12, 12, 12, 12]); wrap_all(ws, 2)

ws = wb.create_sheet('经济参数')
ws.append(['参数', '数值', '说明']); style_header(ws, 1, 3)
for r in [
    ('券面额', fmt_money0(COUPON_FACE), '满¥199可用，7天有效'),
    ('干预组首单客单价(券前)', fmt_money2(AOV_COUPON_GROSS), '用于测算，不作财务入账凭证'),
    ('对照组首单客单价', fmt_money2(AOV_CONTROL_GROSS), '同一观察窗'),
    ('边际贡献率(券前)', pct(CONTRIBUTION_MARGIN_RATE), '商品毛利扣除履约后口径'),
    ('干预组券前GMV', fmt_money2(GROSS_COUPON), '干预组首单数×券前客单价'),
    ('券成本', fmt_money2(COUPON_COST), '核销订单×¥30'),
    ('干预组边际贡献(券后)', fmt_money2(CONTRIBUTION_COUPON), '券前GMV×38%-券成本'),
    ('对照组边际贡献', fmt_money2(CONTRIBUTION_CONTROL), '对照组GMV×38%'),
    ['人均边际贡献差', fmt_money2(INCR_CONTRIB_PER_TREATED_REG), '干预组人均-对照组人均'],
    ['券成本/增量首单', fmt_money2(COUPON_COST_PER_INCREMENTAL_ORDER), '券成本÷对照组规模折算增量首单'],
    ['增量贡献/券成本', pct(COUPON_INCR_ROI, 1), '干预组规模折算增量贡献÷券成本'],
]:
    ws.append(list(r) if isinstance(r, tuple) else r)
autowidth(ws, [26, 18, 64]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件04_新客券干预与对照数据.xlsx'))
print('att04 done')

# ============ 15. 附件05 月度对比与边界判例 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '月度趋势'
write_title(ws, '棉朵BloomBaby · 附件05 月度对比与边界判例（2025-06~11，T+14闭合口径）', 12)
ws.append([])
hdr = ['月份', 'F0注册', 'F1激活', 'F2浏览', 'F3加购', 'F4首单支付', '激活率', '浏览率', '加购率', '支付率', '整体T+14', '券覆盖率/说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for m in MONTHLY:
    rr = rates(m)
    cov = pct(m['coupon_share']) if m['coupon_share'] is not None else '未设券实验'
    ws.append([m['month'], m['f0'], m['f1'], m['f2'], m['f3'], m['f4'], pct(rr['activation']), pct(rr['browse']),
               pct(rr['add']), pct(rr['pay']), pct(rr['overall']), cov + '；' + m['note']])
autowidth(ws, [10, 10, 10, 10, 10, 13, 10, 10, 10, 10, 12, 36]); wrap_all(ws, 3)

ws = wb.create_sheet('10月干预对照')
hdr = ['组别', 'F0注册', 'F1激活', 'F2浏览', 'F3加购', 'F4首单支付', '激活率', '浏览率', '加购率', '支付率', '整体T+14']
ws.append(hdr); style_header(ws, 1, len(hdr))
for label, c in [('10月干预组', OCT_COUPON), ('10月对照组', OCT_CONTROL), ('10月合计', OCT_TOTAL)]:
    rr = rates(c)
    ws.append([label, c['f0'], c['f1'], c['f2'], c['f3'], c['f4'], pct(rr['activation'], 2), pct(rr['browse'], 2),
               pct(rr['add'], 2), pct(rr['pay'], 2), pct(rr['overall'], 2)])
autowidth(ws, [14, 10, 10, 10, 10, 13, 10, 10, 10, 10, 12]); wrap_all(ws, 2)

ws = wb.create_sheet('月环比分解')
ws.append(['项目', '数值(pp)', '公式/解释']); style_header(ws, 1, 3)
for r in [
    ('11月vs10月整体CVR差', mom_diff * 100, '16.79%-13.21%'),
    ('券覆盖率效应', coverage_effect * 100, '(11月覆盖率-10月覆盖率)×10月组间率差'),
    ('干预组内变化', within_coupon_effect * 100, '11月覆盖率×(11月干预组CVR-10月干预组CVR)'),
    ('对照组内变化', within_control_effect * 100, '11月对照占比×(11月对照组CVR-10月对照组CVR)'),
    ('分解校验', coverage_effect * 100 + within_coupon_effect * 100 + within_control_effect * 100, '三项相加必须等于整体CVR差'),
]:
    ws.append([r[0], round(r[1], 3), r[2]])
autowidth(ws, [24, 14, 78]); wrap_all(ws, 2)

ws = wb.create_sheet('边界判例')
ws.append(['判例ID', '类型', '数量', '处理口径', '漏斗影响']); style_header(ws, 1, 5)
for r in BOUNDARY_CASES:
    ws.append(list(r))
ws.append(['B-00', '原始注册回勾', RAW_REGISTRATIONS, '有效注册45,000+剔除1,059=原始注册46,059', '勾稽通过'])
autowidth(ws, [9, 22, 10, 70, 40]); wrap_all(ws, 2)

ws = wb.create_sheet('数据质量说明')
ws.append(['说明项', '内容']); style_header(ws, 1, 2)
for r in [
    ('粒度差异', '附件02为cohort×渠道×设备×组别明细；附件03为cohort×组别周期分布；附件05月度表仅作趋势，不可与120行单元格逐行相加。'),
    ('随机分配审计', f"11月干预组{fmt_int(ct['f0'])}人、对照组{fmt_int(cc['f0'])}人，干预占比{pct(NOV_SHARE, 2)}，因整数分摊与80%目标存在极小偏差。"),
    ('对照组污染', '31名对照组用户因客服补偿获得等值权益，按ITT不迁移分组；该污染会使真实券效果被低估而非高估。'),
    ('跨月归属', '首单按注册cohort归属11月；支付发生在12月不回溯改变11月注册规模。'),
    ('样本归因限制', '环节流失原因来自行为标签+退出调研样本，样本覆盖率20.4%~47.2%；只能解释方向，不能把样本占比当全量人数。'),
]:
    ws.append(list(r))
autowidth(ws, [18, 110]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件05_月度对比与边界判例.xlsx'))
print('att05 done')

# ============ 16. 交付物《新客注册到首单漏斗月度诊断报告.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '月度诊断总览'
write_title(ws, '棉朵BloomBaby · 新客注册到首单漏斗月度诊断报告 · Sheet1 月度诊断总览', 5)
ws.append([])
ws.append(['项目', '结论/数值', '依据', '管理含义', '优先级']); style_header(ws, ws.max_row, 5)
summary_rows = [
    ('报告范围', f'{MONTH_LABEL}注册新客45,000人；{OBS_WINDOW}', '附件01 NF-003/004', '所有cohort无右截断，可闭环评估T+14', '—'),
    ('总漏斗', f"45,000→33,244→28,276→11,367→7,556；整体{pct(TOTAL_RATES['overall'], 2)}", '附件02总账', '整体达16%绿灯但激活/加购未达阈值', '—'),
    ('最大流失', f"浏览→加购流失{fmt_int(TOTAL_LOSS[2])}人，占未首单用户{pct(TOTAL_LOSS[2] / NON_CONVERTED)}", '附件02/03', '商品决策效率是第一规模瓶颈', 'P0'),
    ('cohort结论', f"W4整体14.68%低于月均值2.11pp；W5短cohort 19.67%最高", '附件02 cohort汇总', '黑五前付费扩量质量拖累，黑五周末高意向', 'P0'),
    ('券干预结论', f"干预组17.46% vs 对照组14.12%，差+3.34pp，z={z_pooled:.3f}，95%CI {ci_low * 100:.2f}~{ci_high * 100:.2f}pp", '附件04', '券效果显著但主要作用于加购/支付，不解决浏览发现', 'P0'),
    ('周期结论', f"干预组T+7累计90.0% vs 对照组80.0%；全量T+3累计69.8%", '附件03', '券显著压缩首单决策周期，T+8~14仍有11.7%全量尾段', 'P1'),
    ('月度结论', f"11月整体16.79% vs 10月13.21%，+3.58pp；覆盖率效应仅+0.29pp", '附件05', '月度改善主要来自组内转化改善与高意向流量，不可全归因于券', 'P1'),
]
for r in summary_rows:
    ws.append(list(r))
autowidth(ws, [16, 48, 22, 48, 8]); wrap_all(ws, 3)

ws = wb.create_sheet('漏斗总览与月对比')
write_title(ws, 'Sheet2 漏斗总览与月对比', 12)
ws.append([])
hdr = ['月份/组别', 'F0注册', 'F1激活', 'F2浏览', 'F3加购', 'F4首单支付', '激活率', '浏览率', '加购率', '支付率', '整体T+14', '环比/差异']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rr = TOTAL_RATES
ws.append(['2025-11合计', TOTAL['f0'], TOTAL['f1'], TOTAL['f2'], TOTAL['f3'], TOTAL['f4'],
           pct(rr['activation'], 2), pct(rr['browse'], 2), pct(rr['add'], 2), pct(rr['pay'], 2), pct(rr['overall'], 2),
           pp(rr['overall'] - OCT_TOTAL_RATES['overall'], 2) + ' vs 10月'])
rr8 = OCT_TOTAL_RATES
ws.append(['2025-10合计', OCT_TOTAL['f0'], OCT_TOTAL['f1'], OCT_TOTAL['f2'], OCT_TOTAL['f3'], OCT_TOTAL['f4'],
           pct(rr8['activation'], 2), pct(rr8['browse'], 2), pct(rr8['add'], 2), pct(rr8['pay'], 2), pct(rr8['overall'], 2), '基期'])
for key, c in [('11月干预组', ct), ('11月对照组', cc)]:
    rr2 = rates(c)
    ws.append([key, c['f0'], c['f1'], c['f2'], c['f3'], c['f4'], pct(rr2['activation'], 2), pct(rr2['browse'], 2),
               pct(rr2['add'], 2), pct(rr2['pay'], 2), pct(rr2['overall'], 2), 'ITT'])
ws.append([])
ws.append(['11月环节流失', TOTAL_LOSS[0], TOTAL_LOSS[1], TOTAL_LOSS[2], TOTAL_LOSS[3], '', '', '', '', '', '', '按四个环节'])
autowidth(ws, [14, 10, 10, 10, 10, 13, 10, 10, 10, 10, 12, 14]); wrap_all(ws, 3)

ws = wb.create_sheet('Cohort分层诊断')
write_title(ws, 'Sheet3 按注册周cohort分层诊断', 13)
ws.append([])
hdr = ['cohort', '注册周', '天数', 'F0注册', 'F1激活', 'F2浏览', 'F3加购', 'F4首单支付', '激活率', '加购率', '支付率', '整体T+14', '诊断']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for d in cohort_diagnosis:
    week = d['cohort']; c = d['counts']; rr2 = d['rates']
    diag = '严重关注：付费扩量低质量' if week == 'W4' else ('正向短cohort' if week == 'W5' else '正常波动')
    ws.append([week, WEEKS[week]['label'], WEEKS[week]['days'], c['f0'], c['f1'], c['f2'], c['f3'], c['f4'],
               pct(rr2['activation'], 2), pct(rr2['add'], 2), pct(rr2['pay'], 2), pct(rr2['overall'], 2), diag])
autowidth(ws, [8, 14, 7, 10, 10, 10, 10, 13, 10, 10, 10, 12, 28]); wrap_all(ws, 3)

ws = wb.create_sheet('渠道设备诊断')
write_title(ws, 'Sheet4 渠道与设备分层诊断', 12)
ws.append([])
hdr = ['维度', '类型', 'F0注册', 'F4首单支付', '激活率', '浏览率', '加购率', '支付率', '整体T+14', '注册占比', '诊断']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for k in ['paid', 'organic', 'kol', 'offline']:
    c = BY_CHANNEL[k]; rr2 = rates(c)
    diag = {'paid': '量最大但质量最低', 'organic': '中量中质', 'kol': '高加购高转化', 'offline': '高意图高质量但规模小'}[k]
    ws.append(['渠道', CHANNEL_NAMES[k], c['f0'], c['f4'], pct(rr2['activation']), pct(rr2['browse']), pct(rr2['add']),
               pct(rr2['pay']), pct(rr2['overall']), pct(c['f0'] / TOTAL['f0']), diag])
for k in ['app', 'mini', 'web']:
    c = BY_DEVICE[k]; rr2 = rates(c)
    diag = {'app': '主阵地且整体最高', 'mini': '规模第二表现居中', 'web': '激活与支付显著弱'}[k]
    ws.append(['设备', DEVICE_NAMES[k], c['f0'], c['f4'], pct(rr2['activation']), pct(rr2['browse']), pct(rr2['add']),
               pct(rr2['pay']), pct(rr2['overall']), pct(c['f0'] / TOTAL['f0']), diag])
autowidth(ws, [8, 12, 10, 13, 10, 10, 10, 10, 12, 10, 30]); wrap_all(ws, 3)

ws = wb.create_sheet('券干预效果分解')
write_title(ws, 'Sheet5 券干预效果检验与前向替换分解', 8)
ws.append([])
ws.append(['项目', '干预组', '对照组', '差值/贡献', '占整体差', '统计/公式', '解释', '结论']); style_header(ws, ws.max_row, 8)
for idx, stage in enumerate(STAGE_NAMES):
    metric = ['activation', 'browse', 'add', 'pay'][idx]
    ws.append([stage, pct(rt[metric], 2), pct(rc[metric], 2), pp(rt[metric] - rc[metric], 2),
               pct(stage_effect_share[idx]), pp(stage_effect_rates[idx], 2), '前向替换贡献',
               '显著' if idx != 1 else '几乎无差异'])
ws.append(['整体注册→首单T+14', pct(rt['overall'], 2), pct(rc['overall'], 2), pp(diff_overall, 2), '100.0%',
           f'z={z_pooled:.3f}; p<0.001; 95%CI {ci_low * 100:.2f}~{ci_high * 100:.2f}pp',
           '双比例检验', '效果显著'])
autowidth(ws, [18, 11, 11, 12, 11, 36, 18, 14]); wrap_all(ws, 3)

ws = wb.create_sheet('首单转化周期分布')
write_title(ws, 'Sheet6 首单转化周期分布', 9)
ws.append([])
ws.append(['组别', 'T+14首单数', 'T+0累计', 'T+1累计', 'T+3累计', 'T+7累计', 'T+14累计', 'T+8~14尾段', '结论']); style_header(ws, ws.max_row, 9)
for group in ['coupon', 'control']:
    cg = cycle_group[group]
    conclusion = '券组决策前置，T+7即完成90.0%' if group == 'coupon' else '对照组尾段更长，T+8~14占20.0%'
    ws.append([GROUP_NAMES[group], cg['total'], *[pct(x / cg['total']) for x in cg['cum']], pct(cg['inc'][4] / cg['total']), conclusion])
ws.append(['全量', TOTAL['f4'], *[pct(x / TOTAL['f4']) for x in cycle_all_cum], pct(cycle_all_inc[4] / TOTAL['f4']), 'T+3累计69.8%，T+7累计88.3%'])
autowidth(ws, [12, 13, 10, 10, 10, 10, 11, 12, 44]); wrap_all(ws, 3)

ws = wb.create_sheet('环节流失归因')
write_title(ws, 'Sheet7 环节流失规模与原因归因', 8)
ws.append([])
ws.append(['环节', '流失人数', '占未首单用户', '样本量/覆盖率', 'Top1原因', 'Top2原因', 'Top3原因', '判断']); style_header(ws, ws.max_row, 8)
for idx, key in enumerate(LOSS_STAGE_KEYS):
    loss = TOTAL_LOSS[idx]
    info = LOSS_REASONS[key]
    top = info['reasons'][:3]
    judgment = '第一规模瓶颈' if key == 'F2→F3' else ('第二规模瓶颈' if key == 'F0→F1' else '次级瓶颈')
    ws.append([key, loss, pct(loss / NON_CONVERTED), f"{info['sample']}人/{pct(info['sample'] / loss)}",
               f'{top[0][0]} {top[0][1]}%', f'{top[1][0]} {top[1][1]}%', f'{top[2][0]} {top[2][1]}%', judgment])
autowidth(ws, [10, 11, 14, 16, 28, 28, 28, 14]); wrap_all(ws, 3)

ws = wb.create_sheet('边界判例与数据质量')
write_title(ws, 'Sheet8 边界判例与数据质量', 5)
ws.append([])
ws.append(['判例ID', '类型', '数量', '处理口径', '漏斗影响']); style_header(ws, ws.max_row, 5)
for r in BOUNDARY_CASES:
    ws.append(list(r))
ws.append(['B-00', '原始注册回勾', RAW_REGISTRATIONS, '有效注册45,000+剔除1,059=原始注册46,059', '勾稽通过'])
autowidth(ws, [9, 22, 10, 70, 40]); wrap_all(ws, 3)

ws = wb.create_sheet('优化建议优先级')
write_title(ws, 'Sheet9 优化建议优先级', 7)
ws.append([])
ws.append(['优先级', '行动', '数据依据', '责任方', '建议时限', '敏感性/目标', '备注']); style_header(ws, ws.max_row, 7)
action_rows = [
    ('P0', '重构新手激活引导：把宝宝月龄/孕期阶段填写压缩为2步，并允许先浏览后补全', f"注册→激活73.88%低于75%阈值；F0→F1流失{fmt_int(TOTAL_LOSS[0])}人", '增长产品', '2周内上线A/B', f'激活率+1pp敏感性≈月增{round(activation_plus_1pp_orders)}单', '敏感性不是承诺值'),
    ('P0', '优化商详决策信息：成分安全、尺码选择、评价摘要与券后价前置', f"浏览→加购40.20%低于42%阈值；流失{fmt_int(TOTAL_LOSS[2])}人，占未首单{pct(TOTAL_LOSS[2] / NON_CONVERTED)}", '商品运营+商城产品', '2周内完成首版', f'加购率+1pp敏感性≈月增{round(add_plus_1pp_orders)}单', '第一规模瓶颈'),
    ('P0', '券策略从广撒改为高意图分层：保留加购/浏览高意图提醒，降低无浏览注册直发', f"券效果+3.34pp但券成本{fmt_money0(COUPON_COST)}，券成本/增量首单{fmt_money0(COUPON_COST_PER_INCREMENTAL_ORDER)}", 'CRM+增长分析', '下次月度评审前', '增量贡献/券成本仅29.2%，需提高边际效率', '不否定券效果，反对无差别补贴'),
    ('P1', '治理W4付费扩量质量：下调低意图人群包，保留黑五高意向再营销', 'W4整体14.68%低于月均值2.11pp；付费投放整体14.02%最低', '投放团队', '1周内', 'W4占注册28.4%，拖累全月', '与渠道预算联动'),
    ('P1', '修复PC网页激活与支付链路：登录态同步、移动支付码、表单自动填充', 'PC网页整体13.98%垫底；激活67.11%、支付63.98%', '商城技术', '2周内', 'PC注册占13.2%，改善空间大', '设备专项'),
    ('P1', 'T+8~14尾段改用非券内容触达：月龄场景清单/补货提醒/线下体验预约', '干预组T+8~14仍占10.0%，对照组20.0%；券已过期', 'CRM', '4周内', '减少依赖延期发券', '避免用券续命'),
    ('P2', '固化周报+月报机制：周cohort跟踪、券holdout持续保留、边界判例例行披露', 'W5为短cohort且跨月，若无口径会误判', '数据分析', '常态', '每月T+14闭合后复核', '治理机制'),
]
for r in action_rows:
    ws.append(list(r))
autowidth(ws, [8, 48, 52, 18, 14, 30, 24]); wrap_all(ws, 3)

ws = wb.create_sheet('口径与勾稽审计')
write_title(ws, 'Sheet10 口径与勾稽审计', 4)
ws.append([])
ws.append(['审计项', '结果', '公式/勾稽', '状态']); style_header(ws, ws.max_row, 4)
audit_rows = [
    ('总账闭合', f"45,000→33,244→28,276→11,367→7,556", '120行明细合计=cohort=渠道=设备=干预汇总', '通过'),
    ('整体CVR', pct(TOTAL_RATES['overall'], 2), '7,556÷45,000', '通过'),
    ('周期闭合', 'T+14=7,556', '2,456+1,310+1,511+1,396+883=7,556', '通过'),
    ('干预分解闭合', pp(diff_overall, 2), '+'.join(pp(x, 2) for x in stage_effect_rates) + '=' + pp(diff_overall, 2), '通过'),
    ('月环比分解闭合', pp(mom_diff, 2), '+'.join(pp(x, 2) for x in [coverage_effect, within_coupon_effect, within_control_effect]) + '=' + pp(mom_diff, 2), '通过'),
    ('原始注册回勾', fmt_int(RAW_REGISTRATIONS), '45,000有效+1,059剔除=46,059原始', '通过'),
    ('券核销闭合', f'{REDEEMED:,}单', '各cohort核销合计4,737；券成本=4,737×¥30=¥142,110', '通过'),
]
for r in audit_rows:
    ws.append(list(r))
autowidth(ws, [20, 28, 76, 10]); wrap_all(ws, 3)

deliverable_name = '新客注册到首单漏斗月度诊断报告.xlsx'
wb.save(os.path.join(DEL, deliverable_name))
print('deliverable done')

# ============ 17. stats.json 留证 ============
def cvt_counts(c):
    return dict(c)


def cvt_rates(c):
    return {k: round(v, 8) for k, v in rates(c).items()}

stats = dict(
    report_date=REPORT_DATE,
    month=MONTH_LABEL,
    obs_window=OBS_WINDOW,
    totals=dict(counts=cvt_counts(TOTAL), rates=cvt_rates(TOTAL), losses=TOTAL_LOSS, non_converted=NON_CONVERTED),
    cohorts={w: dict(label=WEEKS[w]['label'], days=WEEKS[w]['days'], counts=cvt_counts(BY_WEEK[w]),
                     rates=cvt_rates(BY_WEEK[w])) for w in WEEKS},
    channels={CHANNEL_NAMES[k]: dict(counts=cvt_counts(BY_CHANNEL[k]), rates=cvt_rates(BY_CHANNEL[k])) for k in BY_CHANNEL},
    devices={DEVICE_NAMES[k]: dict(counts=cvt_counts(BY_DEVICE[k]), rates=cvt_rates(BY_DEVICE[k])) for k in BY_DEVICE},
    intervention={
        'coupon': dict(counts=cvt_counts(ct), rates=cvt_rates(ct)),
        'control': dict(counts=cvt_counts(cc), rates=cvt_rates(cc)),
        'diff_overall_pp': diff_overall * 100,
        'z_pooled': z_pooled,
        'p_value': p_value,
        'ci95_pp': [ci_low * 100, ci_high * 100],
        'incremental_orders_control_scale': incremental_orders_control_scale,
        'stage_effect_pp': [x * 100 for x in stage_effect_rates],
        'stage_effect_share_pct': [x * 100 for x in stage_effect_share],
    },
    cycle={
        'coupon': cycle_group['coupon'],
        'control': cycle_group['control'],
        'all_inc': cycle_all_inc,
        'all_cum': cycle_all_cum,
        'rows': cycle_rows,
    },
    coupon_economics=dict(
        redeemed=REDEEMED, coupon_orders=COUPON_ORDERS, unredeemed_coupon_orders=UNREDEEMED_COUPON_ORDERS,
        coupon_cost=COUPON_COST, gross_coupon=GROSS_COUPON, gross_control=GROSS_CONTROL,
        contribution_coupon=CONTRIBUTION_COUPON, contribution_control=CONTRIBUTION_CONTROL,
        incremental_contribution_per_treated_reg=INCR_CONTRIB_PER_TREATED_REG,
        coupon_cost_per_incremental_order=COUPON_COST_PER_INCREMENTAL_ORDER,
        incremental_roi=COUPON_INCR_ROI,
        redeem_rows=redeem_rows,
    ),
    monthly={
        'rows': [{**m, 'rates': cvt_rates(m)} for m in MONTHLY],
        'oct_coupon': dict(counts=OCT_COUPON, rates=cvt_rates(OCT_COUPON)),
        'oct_control': dict(counts=OCT_CONTROL, rates=cvt_rates(OCT_CONTROL)),
        'mom_diff_pp': mom_diff * 100,
        'decomposition_pp': dict(coverage=coverage_effect * 100, within_coupon=within_coupon_effect * 100,
                                 within_control=within_control_effect * 100),
    },
    loss_attribution={k: dict(loss=TOTAL_LOSS[i], sample=LOSS_REASONS[k]['sample'],
                              coverage=LOSS_REASONS[k]['sample'] / TOTAL_LOSS[i],
                              reasons=LOSS_REASONS[k]['reasons']) for i, k in enumerate(LOSS_STAGE_KEYS)},
    kpi=[dict(metric=x['metric'], value=x['value'], threshold=x['threshold'], ok=x['ok'], gap=x['gap']) for x in KPI_ROWS],
    sensitivity=dict(activation_plus_1pp_orders=activation_plus_1pp_orders,
                     add_plus_1pp_orders=add_plus_1pp_orders),
    boundary=dict(raw_registrations=RAW_REGISTRATIONS, excluded_total=EXCLUDED_TOTAL,
                  control_leakage=CONTROL_LEAKAGE, cases=BOUNDARY_CASES),
    assertions='all_passed_in_gen_data',
)
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
