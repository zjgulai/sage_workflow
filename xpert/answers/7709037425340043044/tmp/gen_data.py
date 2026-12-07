#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7709037425340043044 · 转化率优化工作流/分析用户转化漏斗（P1 meta_hit=true）

场景：棉朵BloomBaby官方商城交易分析组，报告日2025-11-17。
双11主波段大促周报：2025-11-08~11-14（7天）商详→支付存量用户交易漏斗，
对照平销基线周2025-10-11~10-17（7天、同星期对齐）。
漏斗：F0商详浏览→F1加入购物车→F2提交订单→F3发起支付→F4支付成功（会话级、严格嵌套）。
分层：5渠道×2设备（移动端/PC网页）交叉矩阵；支付观察窗=会话后72h，11-17闭合无右截断。

生成 attachments(5份xlsx) + deliverables(1份xlsx) + tmp/stats.json。
所有关键数字由本脚本重算并在写盘前断言勾稽。
"""
import json
import math
import os
import sys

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

REPORT_DATE = '2025-11-17'
PROMO_LABEL = '2025-11-08~11-14（双11主波段，7天）'
BASE_LABEL = '2025-10-11~10-17（平销基线周，7天）'
OBS_WINDOW = '支付观察窗=商详会话后72h；大促周会话观察至2025-11-17闭合，无右截断'
CURRENCY = 'CNY'

# ============ 1. 输入参数：渠道、设备、双周底账 ============
CHANNELS = ['organic', 'paid', 'kol', 'crm', 'offline']
CHANNEL_NAMES = {'organic': '自然流量', 'paid': '付费投放', 'kol': '达人直播',
                 'crm': '私域召回', 'offline': '门店扫码'}
DEVICE_NAMES = {'mobile': '移动端', 'web': 'PC网页'}

# 大促周商详会话 F0=1,150,000；平销基线周 F0=780,000。
PROMO_TOTAL_F0 = 1150000
BASE_TOTAL_F0 = 780000
PROMO_SHARES = {'organic': 0.34, 'paid': 0.26, 'kol': 0.18, 'crm': 0.14, 'offline': 0.08}
BASE_SHARES = {'organic': 0.38, 'paid': 0.20, 'kol': 0.14, 'crm': 0.18, 'offline': 0.10}

DEVICE_SHARES = {
    'organic': {'mobile': 0.80, 'web': 0.20},
    'paid': {'mobile': 0.88, 'web': 0.12},
    'kol': {'mobile': 0.95, 'web': 0.05},
    'crm': {'mobile': 0.85, 'web': 0.15},
    'offline': {'mobile': 0.92, 'web': 0.08},
}

# 条件转化概率：F0→F1加购、F1→F2提交、F2→F3发起支付、F3→F4支付成功。
# 大促周：加购/提交被满减拉动上行；发起支付略降（取消重拍/凑单），支付成功明显恶化。
PROMO_RATES = {
    'organic': (0.30, 0.58, 0.90, 0.78),
    'paid': (0.26, 0.52, 0.88, 0.74),
    'kol': (0.36, 0.50, 0.86, 0.70),
    'crm': (0.40, 0.62, 0.92, 0.82),
    'offline': (0.34, 0.60, 0.90, 0.80),
}
BASE_RATES = {
    'organic': (0.26, 0.55, 0.92, 0.81),
    'paid': (0.22, 0.50, 0.90, 0.77),
    'kol': (0.30, 0.46, 0.88, 0.73),
    'crm': (0.34, 0.58, 0.94, 0.85),
    'offline': (0.30, 0.57, 0.92, 0.83),
}
# PC网页修正：加购/提交略低，支付成功显著弱（登录态/支付方式摩擦）。
DEVICE_ADJ = {'mobile': (0.0, 0.0, 0.0, 0.0), 'web': (-0.02, -0.03, 0.0, -0.06)}

STAGE_KEYS = ['add', 'order', 'payinit', 'paysucc', 'overall']
STAGE_NAMES = ['商详→加购', '加购→提交订单', '提交→发起支付', '发起支付→支付成功']
FUNNEL_NAMES = ['商详浏览', '加入购物车', '提交订单', '发起支付', '支付成功']

# 渠道AOV（支付订单口径，含券后商品金额、不含运费）。大促满减+品类结构上移。
PROMO_AOV = {'organic': 226.0, 'paid': 208.0, 'kol': 246.0, 'crm': 262.0, 'offline': 268.0}
BASE_AOV = {'organic': 202.0, 'paid': 188.0, 'kol': 220.0, 'crm': 238.0, 'offline': 244.0}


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


def fmt_int(n):
    return format(int(round(n)), ',')


def fmt_money0(x):
    return '¥' + format(round(x), ',.0f')


def fmt_money_wan(x):
    return '¥' + format(round(x / 10000, 1), ',.1f') + '万'


# ============ 2. 生成双周 渠道×设备 单元格明细（各10行） ============
def build_week(total_f0, shares, base_rates):
    cells = []
    channel_alloc = allocate_exact(total_f0, shares)
    for ch in CHANNELS:
        dev_alloc = allocate_exact(channel_alloc[ch], DEVICE_SHARES[ch])
        for dev in ['mobile', 'web']:
            n = dev_alloc[dev]
            probs = [max(0.01, min(0.99, base_rates[ch][j] + DEVICE_ADJ[dev][j])) for j in range(4)]
            counts = [n]
            for p in probs:
                counts.append(round_half_up(counts[-1] * p))
            assert counts[0] >= counts[1] >= counts[2] >= counts[3] >= counts[4] >= 0
            cells.append(dict(channel=ch, device=dev,
                              f0=counts[0], f1=counts[1], f2=counts[2], f3=counts[3], f4=counts[4]))
    return cells


promo_cells = build_week(PROMO_TOTAL_F0, PROMO_SHARES, PROMO_RATES)
base_cells = build_week(BASE_TOTAL_F0, BASE_SHARES, BASE_RATES)
assert len(promo_cells) == 10 and len(base_cells) == 10
assert sum(c['f0'] for c in promo_cells) == PROMO_TOTAL_F0
assert sum(c['f0'] for c in base_cells) == BASE_TOTAL_F0


def empty_counts():
    return dict(f0=0, f1=0, f2=0, f3=0, f4=0)


def add_counts(acc, row):
    for k in ['f0', 'f1', 'f2', 'f3', 'f4']:
        acc[k] += row[k]
    return acc


def aggregate(cells, key):
    out = {}
    for r in cells:
        k = r[key]
        out.setdefault(k, empty_counts())
        add_counts(out[k], r)
    return out


def rates(c):
    return dict(add=c['f1'] / c['f0'], order=c['f2'] / c['f1'],
                payinit=c['f3'] / c['f2'], paysucc=c['f4'] / c['f3'],
                overall=c['f4'] / c['f0'])


def stage_losses(c):
    return [c['f0'] - c['f1'], c['f1'] - c['f2'], c['f2'] - c['f3'], c['f3'] - c['f4']]


PROMO = empty_counts()
for r in promo_cells:
    add_counts(PROMO, r)
PROMO_R = rates(PROMO)
PROMO_LOSS = stage_losses(PROMO)
PROMO_NONPAY = PROMO['f0'] - PROMO['f4']

BASE = empty_counts()
for r in base_cells:
    add_counts(BASE, r)
BASE_R = rates(BASE)
BASE_LOSS = stage_losses(BASE)

PROMO_CH = aggregate(promo_cells, 'channel')
PROMO_DEV = aggregate(promo_cells, 'device')
BASE_CH = aggregate(base_cells, 'channel')
BASE_DEV = aggregate(base_cells, 'device')

for dim in [PROMO_CH, PROMO_DEV]:
    assert all(sum(v[k] for v in dim.values()) == PROMO[k] for k in PROMO)
for dim in [BASE_CH, BASE_DEV]:
    assert all(sum(v[k] for v in dim.values()) == BASE[k] for k in BASE)

# 双周差异（pp）
DELTA_R = {k: PROMO_R[k] - BASE_R[k] for k in STAGE_KEYS}

# ============ 3. 大促周日度趋势（按会话日归属；各级人数分摊后逐日勾稽） ============
DAY_LABELS = ['11-08六', '11-09日', '11-10一', '11-11二', '11-12三', '11-13四', '11-14五']
# 11-11为流量尖峰；F4尖峰占比低于F0/F3（当日支付网关降级15分钟+超时关单）。
DAY_W = {
    'f0': [0.11, 0.10, 0.12, 0.22, 0.16, 0.14, 0.15],
    'f1': [0.10, 0.10, 0.12, 0.23, 0.16, 14 / 100, 0.15],
    'f2': [0.10, 0.10, 0.12, 0.23, 0.16, 0.14, 0.15],
    'f3': [0.10, 0.10, 0.12, 0.22, 0.16, 0.15, 0.15],
    'f4': [0.11, 0.11, 0.13, 0.19, 0.16, 0.14, 0.16],
}
for k, w in DAY_W.items():
    assert abs(sum(w) - 1.0) < 1e-9, k
day_rows = []
day_counts = {}
for i, dlabel in enumerate(DAY_LABELS):
    c = dict((k, allocate_exact(PROMO[k], dict(zip(range(7), w)))[i]) for k, w in DAY_W.items())
    assert c['f0'] >= c['f1'] >= c['f2'] >= c['f3'] >= c['f4'], dlabel
    day_rows.append(dict(day=dlabel, **c))
    day_counts[dlabel] = c
for k in ['f0', 'f1', 'f2', 'f3', 'f4']:
    assert sum(r[k] for r in day_rows) == PROMO[k]
DAY_1111 = day_counts['11-11二']
DAY_PAYSUCC = {r['day']: r['f4'] / r['f3'] for r in day_rows}
week_avg_paysucc = PROMO_R['paysucc']
day1111_paysucc_gap = DAY_PAYSUCC['11-11二'] - week_avg_paysucc
assert day1111_paysucc_gap <= -0.03  # 11-11支付成功率低于周均值≥3pp，事件级波动

# ============ 4. GMV 与 AOV ============
PROMO_GMV = sum(PROMO_CH[ch]['f4'] * PROMO_AOV[ch] for ch in CHANNELS)
BASE_GMV = sum(BASE_CH[ch]['f4'] * BASE_AOV[ch] for ch in CHANNELS)
PROMO_AOV_BLEND = PROMO_GMV / PROMO['f4']
BASE_AOV_BLEND = BASE_GMV / BASE['f4']

# ============ 5. 瓶颈判定与量化 ============
# 异常阈值：环节CVR对基线降幅≥3pp为异常、≥5pp为严重异常；绝对流失最大=规模型漏点。
stage_delta = dict(zip(STAGE_NAMES[:4], [DELTA_R[k] for k in ['add', 'order', 'payinit', 'paysucc']]))
ANOMALY_STAGES = [s for s in STAGE_NAMES[:4] if stage_delta[s] <= -0.03]
WATCH_STAGES = [s for s in STAGE_NAMES[:4] if -0.03 < stage_delta[s] <= -0.01]
assert ANOMALY_STAGES == ['发起支付→支付成功']
assert '提交→发起支付' in WATCH_STAGES
# 规模型漏点：绝对流失最大环节 = 商详→加购（CVR改善、非异常）。
assert PROMO_LOSS[0] == max(PROMO_LOSS)
# 支付成功恢复基线水平的周增量订单（敏感性，非承诺值）
PAY_RESTORE_ORDERS = PROMO['f3'] * (BASE_R['paysucc'] - PROMO_R['paysucc'])
ADD_PLUS_1PP = PROMO['f0'] * 0.01 * PROMO_R['order'] * PROMO_R['payinit'] * PROMO_R['paysucc']
ORDER_PLUS_1PP = PROMO['f0'] * PROMO_R['add'] * 0.01 * PROMO_R['payinit'] * PROMO_R['paysucc']
assert PAY_RESTORE_ORDERS > 0

# 渠道×环节流失矩阵（大促周）
CH_LOSS = {ch: stage_losses(PROMO_CH[ch]) for ch in CHANNELS}
for ch in CHANNELS:
    assert sum(CH_LOSS[ch]) == PROMO_CH[ch]['f0'] - PROMO_CH[ch]['f4']
assert sum(CH_LOSS[ch][i] for ch in CHANNELS for i in range(4)) == sum(PROMO_LOSS)

# 单元格结构弱点：单元格环节率低于全周该环节均值≥3pp。
weak_cells = []
for c in promo_cells:
    rr = rates(c)
    flags = []
    for j, m in enumerate(['add', 'order', 'payinit', 'paysucc']):
        if rr[m] - PROMO_R[m] <= -0.03:
            flags.append((STAGE_NAMES[j], rr[m] - PROMO_R[m]))
    if flags:
        weak_cells.append(dict(channel=c['channel'], device=c['device'], flags=flags))

# ============ 6. 环节流失归因样本（行为标签+退出调研合并编码，占比为样本内占比） ============
LOSS_REASONS = {
    'F0→F1': dict(sample=4200, reasons=[
        ('比价跳失/等待更低价的预期', 26), ('规格尺码选择不确定', 20),
        ('评价与成分安全顾虑', 17), ('仅浏览种草无购买计划', 15),
        ('目标SKU缺货或仅预售', 12), ('其他', 10)]),
    'F1→F2': dict(sample=3600, reasons=[
        ('满减/券门槛凑单未达预期', 27), ('运费与配送时效顾虑', 19),
        ('继续比价或等待直播价', 18), ('库存紧张犹豫', 14),
        ('收货地址/拼单问题', 12), ('其他', 10)]),
    'F2→F3': dict(sample=2800, reasons=[
        ('取消重拍/改券凑单', 30), ('比价后主动放弃', 21),
        ('地址/发票等表单摩擦', 16), ('价格或库存变动致订单失效', 15),
        ('超时未支付占位', 10), ('其他', 8)]),
    'F3→F4': dict(sample=3200, reasons=[
        ('支付失败/银行风控拒绝', 31), ('主动取消/临支付改主意', 23),
        ('支付方式不适配（分期/外币卡/限额）', 17), ('支付超时关单', 15),
        ('重复支付去重', 6), ('其他', 8)]),
}
LOSS_STAGE_KEYS = ['F0→F1', 'F1→F2', 'F2→F3', 'F3→F4']
for v in LOSS_REASONS.values():
    assert sum(x[1] for x in v['reasons']) == 100
COVERAGE_FLOORS = {'F0→F1': 0.005, 'F1→F2': 0.02, 'F2→F3': 0.08, 'F3→F4': 0.06}
for i, k in enumerate(LOSS_STAGE_KEYS):
    assert LOSS_REASONS[k]['sample'] / PROMO_LOSS[i] >= COVERAGE_FLOORS[k]

# ============ 7. KPI 阈值 ============
KPI_THRESHOLDS = dict(add=0.28, order=0.55, payinit=0.90, paysucc=0.78, overall=0.10)
KPI_ROWS = []
for key, label in [('add', '商详→加购'), ('order', '加购→提交订单'), ('payinit', '提交→发起支付'),
                   ('paysucc', '发起支付→支付成功'), ('overall', '商详→支付成功整体')]:
    val = PROMO_R[key]
    th = KPI_THRESHOLDS[key]
    KPI_ROWS.append(dict(metric=label, value=val, threshold=th, ok=val >= th, gap=val - th))
assert not KPI_ROWS[3]['ok']   # 支付成功率红灯
assert KPI_ROWS[0]['ok'] and KPI_ROWS[4]['ok']

# ============ 8. 边界判例与数据质量 ============
EXCL_GUEST = 96400       # B-01 游客未登录会话，无法归入存量口径
EXCL_NEWUSER = 58200     # B-02 注册<14天新客会话（新客口径属月度cohort诊断，不入本周报）
EXCL_BOT = 12800         # B-03 爬虫/内部测试流量
EXCL_CROSS = 21500       # B-04 跨境站/海外仓会话，单独标记
EXCLUDED_TOTAL = EXCL_GUEST + EXCL_NEWUSER + EXCL_BOT + EXCL_CROSS
RAW_SESSIONS = PROMO_TOTAL_F0 + EXCLUDED_TOTAL

RISK_CANCEL = 486        # B-06 支付成功后风控事后撤销单（计入F4，质量清单披露）
PRESALE_DEPOSIT = 1240   # B-09 预售定金单（计入F4，尾款待付不重复计）
GATEWAY_AFFECTED = round_half_up(DAY_1111['f3'] * 0.10)  # B-05 网关降级15分钟影响的发起支付量（估算）
LATE_PAY = round_half_up((day_counts['11-13四']['f4'] + day_counts['11-14五']['f4']) * 0.08)  # B-08 跨周支付

BOUNDARY_CASES = [
    ('B-01', '游客未登录会话', EXCL_GUEST, '无注册身份无法判定存量/新客口径', '不计入F0，列入数据质量清单'),
    ('B-02', '注册<14天新客会话', EXCL_NEWUSER, '新客首单口径属于月度cohort诊断（另题）', '不计入F0主口径，单列披露'),
    ('B-03', '爬虫与内部测试流量', EXCL_BOT, '异常UA/内部号段/压测设备', '不计入F0'),
    ('B-04', '跨境站/海外仓会话', EXCL_CROSS, '履约与支付体系不同，单独标记', '不计入本周报漏斗'),
    ('B-05', '11-11支付网关降级', GATEWAY_AFFECTED, '00:12~00:27网关降级15分钟，估算影响发起支付量', '事件披露；当日支付成功率额外下探'),
    ('B-06', '支付后风控撤销单', RISK_CANCEL, '支付成功后被风控撤销', '计入F4，在质量清单披露不回调'),
    ('B-07', '门店扫码跨设备衔接', '口径说明', '扫码后PC打开→App继续下单', '按商详首触设备归因，跨设备不迁移'),
    ('B-08', '跨周支付归属', LATE_PAY, '11-13/11-14会话在11-15~17完成支付', '按商详会话周归属大促周（72h窗已闭合）'),
    ('B-09', '预售定金单', PRESALE_DEPOSIT, '定金支付成功计入F4', '尾款待付不重复计数；GMV仅含定金'),
    ('B-10', '合并/拆分支付单', '口径说明', '一购物车拆多笔支付/多单合并支付', 'F4按支付成功会话计，不按笔数'),
]

# ============ 8b. 关键数字硬断言（写盘前门禁；重算值与冻结值必须一致） ============
assert PROMO == dict(f0=1150000, f1=362121, f2=201276, f3=179657, f4=136638)
assert BASE == dict(f0=780000, f1=213065, f2=113594, f3=104115, f4=83141)
assert [round(PROMO_R[k], 4) for k in STAGE_KEYS] == [0.3149, 0.5558, 0.8926, 0.7605, 0.1188]
assert [round(BASE_R[k], 4) for k in STAGE_KEYS] == [0.2732, 0.5331, 0.9166, 0.7985, 0.1066]
assert [round(DELTA_R[k] * 100, 2) for k in STAGE_KEYS] == [4.17, 2.27, -2.40, -3.80, 1.22]
assert PROMO_LOSS == [787879, 160845, 21619, 43019]
assert BASE_LOSS == [566935, 99471, 9479, 20974]
assert [PROMO_CH[c]['f4'] for c in CHANNELS] == [46012, 25691, 22219, 29390, 13326]
assert [PROMO_CH[c]['f0'] for c in CHANNELS] == [391000, 299000, 207000, 161000, 92000]
assert [BASE_CH[c]['f4'] for c in CHANNELS] == [30373, 11590, 9584, 21556, 10038]
assert PROMO_DEV['mobile'] == dict(f0=994060, f1=316563, f2=176604, f3=157494, f4=120719)
assert PROMO_DEV['web'] == dict(f0=155940, f1=45558, f2=24672, f3=22163, f4=15919)
assert round(rates(PROMO_CH['kol'])['paysucc'], 4) == 0.6973   # 达人直播支付成功率最低
assert round(rates(PROMO_DEV['web'])['paysucc'], 4) == 0.7183  # PC网页支付成功率垫底
assert day_counts['11-11二'] == dict(f0=253000, f1=83288, f2=46293, f3=39524, f4=25961)
assert round(DAY_PAYSUCC['11-11二'], 4) == 0.6568
assert round(day1111_paysucc_gap * 100, 2) == -10.37
assert PROMO_GMV == 32479862 and BASE_GMV == 18002346
assert round(PAY_RESTORE_ORDERS) == 6827 and round(ADD_PLUS_1PP) == 4339
assert RAW_SESSIONS == 1338900 and LATE_PAY == 3279 and GATEWAY_AFFECTED == 3952
assert len(weak_cells) == 5

# ============ 9. 打印关键数字（断言在首跑后冻结） ============
print('== PROMO ==', PROMO, {k: round(v * 100, 2) for k, v in PROMO_R.items()}, 'loss', PROMO_LOSS)
print('== BASE ==', BASE, {k: round(v * 100, 2) for k, v in BASE_R.items()}, 'loss', BASE_LOSS)
print('delta pp:', {k: round(v * 100, 2) for k, v in DELTA_R.items()})
for ch in CHANNELS:
    print('CH', ch, PROMO_CH[ch], {k: round(v * 100, 2) for k, v in rates(PROMO_CH[ch]).items()},
          '| base', {k: round(v * 100, 2) for k, v in rates(BASE_CH[ch]).items()})
for dv in ['mobile', 'web']:
    print('DEV', dv, PROMO_DEV[dv], {k: round(v * 100, 2) for k, v in rates(PROMO_DEV[dv]).items()},
          '| base', {k: round(v * 100, 2) for k, v in rates(BASE_DEV[dv]).items()})
print('cells:')
for c in promo_cells:
    rr = rates(c)
    print(' ', c['channel'], c['device'], [c[k] for k in ['f0', 'f1', 'f2', 'f3', 'f4']],
          [round(rr[k] * 100, 2) for k in STAGE_KEYS])
for c in base_cells:
    rr = rates(c)
    print(' base', c['channel'], c['device'], [c[k] for k in ['f0', 'f1', 'f2', 'f3', 'f4']],
          [round(rr[k] * 100, 2) for k in STAGE_KEYS])
print('days:')
for r in day_rows:
    print(' ', r['day'], [r[k] for k in ['f0', 'f1', 'f2', 'f3', 'f4']],
          'paysucc', round(DAY_PAYSUCC[r['day']] * 100, 2))
print('GMV promo/base:', PROMO_GMV, BASE_GMV, 'AOV blend', PROMO_AOV_BLEND, BASE_AOV_BLEND)
print('weak cells:', weak_cells)
print('PAY_RESTORE_ORDERS', PAY_RESTORE_ORDERS, 'ADD+1pp', ADD_PLUS_1PP, 'ORDER+1pp', ORDER_PLUS_1PP)
print('RAW_SESSIONS', RAW_SESSIONS, 'LATE_PAY', LATE_PAY, 'GATEWAY_AFFECTED', GATEWAY_AFFECTED)

# ============ 10. 附件01 漏斗口径与大促诊断规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '口径规则'
write_title(ws, '棉朵BloomBaby · 附件01 商详→支付漏斗口径与大促诊断规则（PW-001~012）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容', '本报告参数']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rule_rows = [
    ('PW-001', '漏斗定义', '存量用户交易漏斗为会话级严格嵌套五级：F0商详浏览→F1加入购物车→F2提交订单→F3发起支付→F4支付成功；F(i+1)必须是F(i)子集；会话30分钟无操作超时，同会话多次商详浏览去重。', '5级/严格嵌套/会话级'),
    ('PW-002', '分母与CVR', '环节CVR=下一环节会话数÷上一环节会话数；整体CVR=F4÷F0；禁止所有环节统一用F0作分母。', '4个环节CVR+整体CVR'),
    ('PW-003', '双周窗口', '大促周=2025-11-08~11-14（双11主波段7天）；平销基线周=2025-10-11~10-17（7天，同星期对齐）；对比口径为同长度窗口，不做年化或日均修正。', '7天对7天'),
    ('PW-004', '归因口径', '渠道=商详会话前最后一次可识别触点（自然流量/付费投放/达人直播/私域召回/门店扫码）；设备=商详首触设备（移动端=App+微信小程序，PC网页），跨设备行为不迁移归因。', '5渠道×2设备'),
    ('PW-005', '存量用户口径', '主口径为注册满14天的登录用户会话；游客会话、注册<14天新客会话（属月度cohort诊断）、跨境站会话、爬虫/测试流量不计入F0，在边界判例披露。', '存量登录会话'),
    ('PW-006', '观察窗', '支付观察窗=商详会话后72h；大促周会话统一观察至2025-11-17闭合，最晚11-14会话已完成T+72h，无右截断；跨周支付按会话周归属。', 'T+72h闭合'),
    ('PW-007', '异常阈值', '环节CVR对基线周降幅≥3pp为异常、≥5pp为严重异常、升幅≥3pp为显著改善；渠道×设备单元格环节率低于全周该环节均值≥3pp为结构弱点；日度环节率低于周均值≥3pp为事件级波动。', '±3pp/±5pp'),
    ('PW-008', '瓶颈判定', '瓶颈①=对基线降幅最大且触发异常阈值的环节（异常型）；瓶颈②=次一级异常或关注环节；绝对流失最大的环节仅称规模型漏点，不自动等同异常瓶颈；建议优先级与瓶颈判定挂钩。', '异常型vs规模型'),
    ('PW-009', '流失归因', '环节流失归因为行为标签+退出调研合并编码样本；样本内占比不可外推为全量事实；各环节样本覆盖率须达到附件04下限并在报告注明。', '样本归因+覆盖率'),
    ('PW-010', 'GMV口径', 'GMV=Σ渠道支付成功会话数×渠道AOV；AOV为券后商品金额、不含运费；预售定金单仅计定金部分；GMV为运营量级参考，不作财务结论。', 'F4×渠道AOV'),
    ('PW-011', '日度趋势', '日度数据按商详会话日归属；跨日支付归会话日所在周；11-11为流量尖峰日，须结合事件标注解读支付成功率下探。', '7天日度'),
    ('PW-012', '边界披露义务', 'B-01~10边界判例必须在报告披露：剔除项、事件、归因说明、跨期归属、口径限制；未披露的判例视同口径缺失。', 'B-01~10'),
]
for r in rule_rows:
    ws.append(list(r))
autowidth(ws, [10, 18, 110, 24]); wrap_all(ws, 3)

ws = wb.create_sheet('KPI阈值')
ws.append(['指标', '绿灯阈值', '关注阈值', '严重阈值', '说明']); style_header(ws, 1, 5)
for r in [
    ('商详→加购', '≥28%', '对基线降≥3pp', '对基线降≥5pp', '大促满减拉动下应上行'),
    ('加购→提交订单', '≥55%', '对基线降≥3pp', '对基线降≥5pp', '凑单与运费影响'),
    ('提交→发起支付', '≥90%', '对基线降≥1pp且<3pp为关注', '对基线降≥3pp', '取消重拍/订单失效影响'),
    ('发起支付→支付成功', '≥78%', '对基线降≥3pp', '对基线降≥5pp', '支付网关/风控/取消影响'),
    ('商详→支付成功整体', '≥10%', '环比下降≥2pp', '环比下降≥4pp', '周报经营管理指标'),
]:
    ws.append(list(r))
autowidth(ws, [20, 12, 26, 16, 44]); wrap_all(ws, 2)

ws = wb.create_sheet('字段字典')
ws.append(['字段', '定义', '权威来源']); style_header(ws, 1, 3)
for r in [
    ('F0商详浏览', '存量登录用户进入商品详情页的会话数（同会话去重）', '附件02/03明细'),
    ('F1加入购物车', '会话内至少加购1件商品', '附件02/03明细'),
    ('F2提交订单', '会话内提交结算订单（未支付也可计入）', '附件02/03明细'),
    ('F3发起支付', '会话内调起支付收银台', '附件02/03明细'),
    ('F4支付成功', '会话后72h内支付成功（含预售定金）', '附件02/03明细'),
    ('渠道', '商详前最后可识别触点：自然流量/付费投放/达人直播/私域召回/门店扫码', 'PW-004'),
    ('设备', '商详首触设备：移动端(App+小程序)/PC网页', 'PW-004'),
    ('环节流失', '上一环节会话数-下一环节会话数（绝对量）', 'PW-002'),
]:
    ws.append(list(r))
autowidth(ws, [16, 90, 20]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件01_漏斗口径与大促诊断规则.xlsx'))
print('att01 done')


def write_week_workbook(path, title, cells, total, total_r, label, with_daily=False):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '渠道设备明细'
    write_title(ws, title + ' · 渠道×设备漏斗明细（10行）', 12)
    ws.append([])
    hdr = ['渠道', '设备', 'F0商详浏览', 'F1加购', 'F2提交订单', 'F3发起支付', 'F4支付成功',
           '商详→加购', '加购→提交', '提交→发起支付', '支付成功率', '整体CVR']
    ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
    for c in cells:
        rr = rates(c)
        ws.append([CHANNEL_NAMES[c['channel']], DEVICE_NAMES[c['device']],
                   c['f0'], c['f1'], c['f2'], c['f3'], c['f4'],
                   pct(rr['add'], 2), pct(rr['order'], 2), pct(rr['payinit'], 2),
                   pct(rr['paysucc'], 2), pct(rr['overall'], 2)])
    ws.append(['合计', '', total['f0'], total['f1'], total['f2'], total['f3'], total['f4'],
               pct(total_r['add'], 2), pct(total_r['order'], 2), pct(total_r['payinit'], 2),
               pct(total_r['paysucc'], 2), pct(total_r['overall'], 2)])
    autowidth(ws, [12, 10, 12, 10, 12, 12, 12, 11, 11, 13, 11, 10]); wrap_all(ws, 3)

    for sheet_name, agg, names in [('渠道汇总', aggregate(cells, 'channel'), CHANNEL_NAMES),
                                   ('设备汇总', aggregate(cells, 'device'), DEVICE_NAMES)]:
        ws = wb.create_sheet(sheet_name)
        ws.append(['维度', 'F0商详浏览', 'F1加购', 'F2提交订单', 'F3发起支付', 'F4支付成功',
                   '加购率', '提交率', '发起支付率', '支付成功率', '整体CVR', 'F0占比'])
        style_header(ws, 1, 12)
        for k in sorted(agg):
            c = agg[k]; rr = rates(c)
            ws.append([names[k], c['f0'], c['f1'], c['f2'], c['f3'], c['f4'],
                       pct(rr['add'], 2), pct(rr['order'], 2), pct(rr['payinit'], 2),
                       pct(rr['paysucc'], 2), pct(rr['overall'], 2), pct(c['f0'] / total['f0'], 1)])
        autowidth(ws, [12, 12, 10, 12, 12, 12, 10, 10, 12, 11, 10, 9]); wrap_all(ws, 2)

    if with_daily:
        ws = wb.create_sheet('日度趋势')
        write_title(ws, '大促周日度漏斗（按商详会话日归属；跨日支付归会话周）', 11)
        ws.append([])
        hdr = ['日期', 'F0商详浏览', 'F1加购', 'F2提交订单', 'F3发起支付', 'F4支付成功',
               '加购率', '提交率', '发起支付率', '支付成功率', '备注']
        ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
        for r in day_rows:
            drr = dict(add=r['f1'] / r['f0'], order=r['f2'] / r['f1'],
                       payinit=r['f3'] / r['f2'], paysucc=r['f4'] / r['f3'])
            note = '流量尖峰；00:12~00:27支付网关降级15分钟' if r['day'] == '11-11二' else ''
            ws.append([r['day'], r['f0'], r['f1'], r['f2'], r['f3'], r['f4'],
                       pct(drr['add'], 1), pct(drr['order'], 1), pct(drr['payinit'], 1),
                       pct(drr['paysucc'], 1), note])
        autowidth(ws, [10, 12, 10, 12, 12, 12, 9, 9, 12, 11, 46]); wrap_all(ws, 3)

    ws = wb.create_sheet('勾稽校验')
    ws.append(['校验项', '结果', '说明']); style_header(ws, 1, 3)
    for r in [
        ('明细行数', '10行', '5渠道×2设备'),
        ('F0勾稽', fmt_int(total['f0']), '明细合计=渠道汇总=设备汇总=' + fmt_int(total['f0'])),
        ('嵌套勾稽', '通过', '每行均满足F0≥F1≥F2≥F3≥F4'),
        ('整体CVR', pct(total_r['overall'], 2), f"{fmt_int(total['f4'])}÷{fmt_int(total['f0'])}"),
        ('窗口', label, '双周均为7天闭合窗口'),
    ]:
        ws.append(list(r))
    autowidth(ws, [16, 16, 80]); wrap_all(ws, 2)
    wb.save(path)


write_week_workbook(os.path.join(ATT, '附件02_大促周渠道设备漏斗明细.xlsx'),
                    '棉朵BloomBaby · 附件02 大促周' + PROMO_LABEL, promo_cells, PROMO, PROMO_R,
                    PROMO_LABEL, with_daily=True)
print('att02 done')

write_week_workbook(os.path.join(ATT, '附件03_平销基线周对照数据.xlsx'),
                    '棉朵BloomBaby · 附件03 平销基线周' + BASE_LABEL, base_cells, BASE, BASE_R,
                    BASE_LABEL, with_daily=False)
print('att03 done')

# 附件03追加“双周对比差值”sheet：重开写入
wb = openpyxl.load_workbook(os.path.join(ATT, '附件03_平销基线周对照数据.xlsx'))
ws = wb.create_sheet('大促vs基线差值')
write_title(ws, '大促周 vs 平销基线周 · 环节CVR差值（pp，正=大促更优）', 7)
ws.append([])
hdr = ['维度', '商详→加购', '加购→提交', '提交→发起支付', '支付成功率', '整体CVR', '判定']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
ws.append(['全店合计', pp(DELTA_R['add'], 2), pp(DELTA_R['order'], 2), pp(DELTA_R['payinit'], 2),
           pp(DELTA_R['paysucc'], 2), pp(DELTA_R['overall'], 2), '支付成功率异常'])
for ch in CHANNELS:
    rp = rates(PROMO_CH[ch]); rb = rates(BASE_CH[ch])
    ws.append([CHANNEL_NAMES[ch], pp(rp['add'] - rb['add'], 2), pp(rp['order'] - rb['order'], 2),
               pp(rp['payinit'] - rb['payinit'], 2), pp(rp['paysucc'] - rb['paysucc'], 2),
               pp(rp['overall'] - rb['overall'], 2), ''])
for dv in ['mobile', 'web']:
    rp = rates(PROMO_DEV[dv]); rb = rates(BASE_DEV[dv])
    ws.append([DEVICE_NAMES[dv], pp(rp['add'] - rb['add'], 2), pp(rp['order'] - rb['order'], 2),
               pp(rp['payinit'] - rb['payinit'], 2), pp(rp['paysucc'] - rb['paysucc'], 2),
               pp(rp['overall'] - rb['overall'], 2), ''])
autowidth(ws, [12, 12, 12, 15, 12, 10, 16]); wrap_all(ws, 3)
wb.save(os.path.join(ATT, '附件03_平销基线周对照数据.xlsx'))
print('att03 compare sheet done')

# ============ 11. 附件04 环节流失归因样本 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '环节流失总览'
write_title(ws, '棉朵BloomBaby · 附件04 大促周环节流失规模与归因样本', 7)
ws.append([])
hdr = ['环节', '流失会话数', '占未支付会话', '样本量', '样本覆盖率', '覆盖率下限', '判定']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
judgments = ['规模型漏点（绝对流失最大，CVR改善）', '次级瓶颈', '关注（对基线-2~3pp）', '异常瓶颈①（对基线≥3pp）']
for i, key in enumerate(LOSS_STAGE_KEYS):
    info = LOSS_REASONS[key]
    ws.append([STAGE_NAMES[i], PROMO_LOSS[i], pct(PROMO_LOSS[i] / PROMO_NONPAY, 1),
               info['sample'], pct(info['sample'] / PROMO_LOSS[i], 2),
               pct(COVERAGE_FLOORS[key], 2), judgments[i]])
autowidth(ws, [18, 12, 13, 9, 12, 12, 40]); wrap_all(ws, 3)

ws = wb.create_sheet('归因样本明细')
write_title(ws, '环节流失归因样本（行为标签+退出调研合并编码；占比为样本内占比，不可外推全量）', 6)
ws.append([])
hdr = ['环节', '环节流失会话数', '样本量', '原因排序', '流失原因', '样本内占比']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i, key in enumerate(LOSS_STAGE_KEYS):
    info = LOSS_REASONS[key]
    for rank, (reason, share) in enumerate(info['reasons'], 1):
        ws.append([STAGE_NAMES[i], PROMO_LOSS[i] if rank == 1 else '',
                   info['sample'] if rank == 1 else '', rank, reason, f'{share}%'])
autowidth(ws, [18, 14, 9, 9, 40, 11]); wrap_all(ws, 3)

ws = wb.create_sheet('渠道×环节流失矩阵')
write_title(ws, '大促周 渠道×环节 流失矩阵（绝对会话数；行合计=该渠道未支付会话）', 7)
ws.append([])
hdr = ['渠道', '商详→加购流失', '加购→提交流失', '提交→发起支付流失', '支付未成功流失', '未支付合计', '渠道F0']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for ch in CHANNELS:
    lo = CH_LOSS[ch]
    ws.append([CHANNEL_NAMES[ch], lo[0], lo[1], lo[2], lo[3], sum(lo), PROMO_CH[ch]['f0']])
ws.append(['合计', *PROMO_LOSS, sum(PROMO_LOSS), PROMO['f0']])
autowidth(ws, [12, 15, 15, 17, 15, 12, 10]); wrap_all(ws, 3)

ws = wb.create_sheet('单元格结构弱点')
write_title(ws, '渠道×设备单元格环节率低于全周均值≥3pp的结构弱点', 5)
ws.append([])
hdr = ['渠道', '设备', '环节', '单元格CVR', '距全周均值']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for wc in weak_cells:
    c = next(x for x in promo_cells if x['channel'] == wc['channel'] and x['device'] == wc['device'])
    rr = rates(c)
    for stage, gap in wc['flags']:
        m = {'商详→加购': 'add', '加购→提交订单': 'order', '提交→发起支付': 'payinit',
             '发起支付→支付成功': 'paysucc'}[stage]
        ws.append([CHANNEL_NAMES[wc['channel']], DEVICE_NAMES[wc['device']], stage,
                   pct(rr[m], 2), pp(gap, 2)])
autowidth(ws, [12, 10, 20, 12, 14]); wrap_all(ws, 3)
wb.save(os.path.join(ATT, '附件04_环节流失归因样本.xlsx'))
print('att04 done')

# ============ 12. 附件05 大促机制与边界判例 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '大促机制参数'
write_title(ws, '棉朵BloomBaby · 附件05 双11大促机制与口径参数', 4)
ws.append([])
ws.append(['参数', '取值', '说明', '口径影响']); style_header(ws, ws.max_row, 4)
for r in [
    ('大促波段', '2025-11-08~11-14', '双11主波段；11-11为流量与成交尖峰日', '大促周F0较基线周+47.4%'),
    ('满减机制', '跨店每满¥300减¥50，上不封顶', '大额件（婴儿车/安全座椅）客单上移', 'AOV上行'),
    ('店铺券', '¥20无门槛/¥60满¥399/会员专享¥100满¥599', '结算页自动核销；不发新客券（新客券属月度cohort干预）', '影响加购→提交'),
    ('达人直播排期', '11-08/11-10/11-11三场头部达人直播', '直播价限时，冲动加购比例高', '达人直播加购率高、支付率低'),
    ('预售机制', '部分大件SKU 11-08起付定金¥50锁价', '定金支付计入F4，尾款11-15后支付不计本周', 'GMV仅含定金部分'),
    ('支付通道', 'App支付/微信支付/支付宝/分期/银联云闪付', '11-11 00:12~00:27网关降级15分钟', '当日支付成功率事件级下探'),
    ('库存策略', '热销纸尿裤/奶粉前置备货；部分SKU大促周售罄', '缺货SKU商详仍计入F0', '商详→加购流失归因含缺货项'),
]:
    ws.append(list(r))
autowidth(ws, [14, 40, 52, 22]); wrap_all(ws, 3)

ws = wb.create_sheet('AOV与GMV参数')
write_title(ws, '渠道AOV参数（券后商品金额、不含运费；GMV=F4×渠道AOV）', 6)
ws.append([])
hdr = ['渠道', '大促周AOV', '基线周AOV', '大促周F4', '基线周F4', '大促周GMV']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for ch in CHANNELS:
    ws.append([CHANNEL_NAMES[ch], f'¥{PROMO_AOV[ch]:.0f}', f'¥{BASE_AOV[ch]:.0f}',
               PROMO_CH[ch]['f4'], BASE_CH[ch]['f4'],
               fmt_money0(PROMO_CH[ch]['f4'] * PROMO_AOV[ch])])
ws.append(['合计/混合', fmt_money0(PROMO_AOV_BLEND), fmt_money0(BASE_AOV_BLEND),
           PROMO['f4'], BASE['f4'], fmt_money0(PROMO_GMV)])
autowidth(ws, [12, 12, 12, 11, 11, 16]); wrap_all(ws, 3)

ws = wb.create_sheet('边界判例')
write_title(ws, 'B-01~10 边界判例与处理口径（报告必须披露）', 5)
ws.append([])
ws.append(['判例ID', '类型', '数量/规模', '说明', '处理口径']); style_header(ws, ws.max_row, 5)
for r in BOUNDARY_CASES:
    ws.append(list(r))
autowidth(ws, [9, 24, 12, 52, 44]); wrap_all(ws, 3)

ws = wb.create_sheet('原始会话回勾')
ws.append(['项目', '会话数', '说明']); style_header(ws, 1, 3)
for r in [
    ('原始商详会话', RAW_SESSIONS, '大促周埋点原始量'),
    ('剔除：游客未登录', -EXCL_GUEST, 'B-01'),
    ('剔除：注册<14天新客', -EXCL_NEWUSER, 'B-02'),
    ('剔除：爬虫/测试', -EXCL_BOT, 'B-03'),
    ('剔除：跨境站会话', -EXCL_CROSS, 'B-04'),
    ('有效F0（存量口径）', PROMO_TOTAL_F0, '与附件02合计勾稽'),
]:
    ws.append(list(r))
autowidth(ws, [24, 14, 50]); wrap_all(ws, 2)

ws = wb.create_sheet('数据质量说明')
ws.append(['事项', '说明']); style_header(ws, 1, 2)
for r in [
    ('埋点可靠性', '商详/加购/下单/支付事件由服务端日志+客户端埋点双写核对，差异率<0.3%'),
    ('会话去重', '同用户30分钟内多tab/多次进入同一商品页合并为1个商详会话'),
    ('归因误差', '渠道末触点归因在站内跳转场景存在约±1.5%边界误差'),
    ('样本代表性', '退出调研样本为大促周投放拦截，偏向可触达用户；深沉默流失用户覆盖不足'),
    ('粒度限制', '渠道×设备明细可与合计勾稽；日度数据为独立分摊口径，不可与单元格明细交叉相加'),
    ('事件影响', '11-11网关降级影响为工程侧估算量级，非逐会话实测'),
]:
    ws.append(list(r))
autowidth(ws, [16, 100]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件05_大促机制与边界判例.xlsx'))
print('att05 done')

# ============ 13. 交付物：大促周报 xlsx（10 sheet） ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '周报总览与结论'
write_title(ws, 'Sheet1 商详→支付全漏斗大促周报 · 总览与结论', 5)
ws.append([])
ws.append(['项目', '内容', '大促周', '基线周', '差异']); style_header(ws, ws.max_row, 5)
for r in [
    ('报告范围', f'棉朵BloomBaby官方商城存量用户交易漏斗大促周报；报告日{REPORT_DATE}', PROMO_LABEL, BASE_LABEL, '7天对7天同星期对齐'),
    ('F0商详会话', '存量登录用户商详会话（剔除游客/新客/跨境/爬虫）', fmt_int(PROMO['f0']), fmt_int(BASE['f0']), pp(PROMO['f0'] / BASE['f0'] - 1, 1)),
    ('支付成功订单', 'F4支付成功会话', fmt_int(PROMO['f4']), fmt_int(BASE['f4']), pp(PROMO['f4'] / BASE['f4'] - 1, 1)),
    ('整体CVR', '商详→支付成功', pct(PROMO_R['overall'], 2), pct(BASE_R['overall'], 2), pp(DELTA_R['overall'], 2)),
    ('估算GMV', 'F4×渠道AOV合计（量级参考）', fmt_money_wan(PROMO_GMV), fmt_money_wan(BASE_GMV), pp(PROMO_GMV / BASE_GMV - 1, 1)),
    ('核心结论1', '大促拉动加购与提交上行，但整体改善被支付环节侵蚀', '支付成功率' + pct(PROMO_R['paysucc'], 2), pct(BASE_R['paysucc'], 2), pp(DELTA_R['paysucc'], 2) + '异常'),
    ('核心结论2', '最大绝对流失在商详→加购（规模型漏点），非异常瓶颈', fmt_int(PROMO_LOSS[0]) + '会话流失', '', 'CVR反而' + pp(DELTA_R['add'], 2)),
    ('核心结论3', '结构性弱点集中在PC网页支付与达人直播支付兑现', 'PC支付成功率' + pct(rates(PROMO_DEV['web'])['paysucc'], 2), '', '达人直播' + pct(rates(PROMO_CH['kol'])['paysucc'], 2)),
]:
    ws.append(list(r))
autowidth(ws, [14, 52, 26, 20, 24]); wrap_all(ws, 3)

ws = wb.create_sheet('漏斗总览与基线对比')
write_title(ws, 'Sheet2 漏斗总览与基线对比', 12)
ws.append([])
hdr = ['周期', 'F0商详', 'F1加购', 'F2提交订单', 'F3发起支付', 'F4支付成功',
       '加购率', '提交率', '发起支付率', '支付成功率', '整体CVR', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
ws.append(['大促周', PROMO['f0'], PROMO['f1'], PROMO['f2'], PROMO['f3'], PROMO['f4'],
           pct(PROMO_R['add'], 2), pct(PROMO_R['order'], 2), pct(PROMO_R['payinit'], 2),
           pct(PROMO_R['paysucc'], 2), pct(PROMO_R['overall'], 2), '2025-11-08~11-14'])
ws.append(['基线周', BASE['f0'], BASE['f1'], BASE['f2'], BASE['f3'], BASE['f4'],
           pct(BASE_R['add'], 2), pct(BASE_R['order'], 2), pct(BASE_R['payinit'], 2),
           pct(BASE_R['paysucc'], 2), pct(BASE_R['overall'], 2), '2025-10-11~10-17'])
ws.append(['差值pp', '', '', '', '', '', pp(DELTA_R['add'], 2), pp(DELTA_R['order'], 2),
           pp(DELTA_R['payinit'], 2), pp(DELTA_R['paysucc'], 2), pp(DELTA_R['overall'], 2), '支付成功率异常'])
ws.append([])
ws.append(['大促周环节流失', PROMO_LOSS[0], PROMO_LOSS[1], PROMO_LOSS[2], PROMO_LOSS[3], '',
           '', '', '', '', '', '占未支付合计' + pct(sum(PROMO_LOSS) / PROMO_NONPAY, 0)])
autowidth(ws, [12, 12, 10, 12, 12, 12, 9, 9, 12, 11, 10, 24]); wrap_all(ws, 3)

ws = wb.create_sheet('渠道设备交叉矩阵')
write_title(ws, 'Sheet3 大促周 渠道×设备 交叉分层矩阵（10单元格）', 13)
ws.append([])
hdr = ['渠道', '设备', 'F0商详', 'F4支付成功', '加购率', '提交率', '发起支付率', '支付成功率',
       '整体CVR', 'F0占比', 'GMV', '距全周支付成功率', '弱点标记']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in promo_cells:
    rr = rates(c)
    flags = next((w['flags'] for w in weak_cells
                  if w['channel'] == c['channel'] and w['device'] == c['device']), [])
    ws.append([CHANNEL_NAMES[c['channel']], DEVICE_NAMES[c['device']], c['f0'], c['f4'],
               pct(rr['add'], 2), pct(rr['order'], 2), pct(rr['payinit'], 2), pct(rr['paysucc'], 2),
               pct(rr['overall'], 2), pct(c['f0'] / PROMO['f0'], 1),
               fmt_money0(c['f4'] * PROMO_AOV[c['channel']]),
               pp(rr['paysucc'] - PROMO_R['paysucc'], 2),
               '、'.join(s for s, _ in flags) if flags else ''])
autowidth(ws, [12, 10, 11, 11, 9, 9, 12, 11, 10, 9, 14, 15, 26]); wrap_all(ws, 3)

ws = wb.create_sheet('渠道诊断')
write_title(ws, 'Sheet4 渠道分层诊断（大促周，附基线对比）', 10)
ws.append([])
hdr = ['渠道', 'F0商详', 'F0占比', 'F4支付成功', '加购率', '支付成功率', '整体CVR',
       '对基线支付成功率', '对基线整体CVR', '诊断']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
diag_map = {
    'organic': '量最大、转化中上；支付成功率高于均值',
    'paid': '量第二但整体偏低；大促扩量带来低意图流量',
    'kol': '加购率最高但支付兑现最低；直播冲动消费特征',
    'crm': '整体CVR最高；会员高意图，大促主承接',
    'offline': '规模最小但转化质量高；门店扫码强意图',
}
for ch in CHANNELS:
    rp = rates(PROMO_CH[ch]); rb = rates(BASE_CH[ch]); c = PROMO_CH[ch]
    ws.append([CHANNEL_NAMES[ch], c['f0'], pct(c['f0'] / PROMO['f0'], 1), c['f4'],
               pct(rp['add'], 2), pct(rp['paysucc'], 2), pct(rp['overall'], 2),
               pp(rp['paysucc'] - rb['paysucc'], 2), pp(rp['overall'] - rb['overall'], 2), diag_map[ch]])
autowidth(ws, [12, 11, 8, 11, 9, 11, 10, 16, 14, 46]); wrap_all(ws, 3)

ws = wb.create_sheet('设备诊断')
write_title(ws, 'Sheet5 设备分层诊断（移动端 vs PC网页）', 9)
ws.append([])
hdr = ['设备', 'F0商详', 'F0占比', 'F4支付成功', '加购率', '发起支付率', '支付成功率',
       '整体CVR', '诊断']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
dev_diag = {'mobile': '主力设备；支付成功率高于全周均值',
            'web': '支付成功率显著弱于移动端；登录态/支付方式摩擦'}
for dv in ['mobile', 'web']:
    rp = rates(PROMO_DEV[dv]); c = PROMO_DEV[dv]
    ws.append([DEVICE_NAMES[dv], c['f0'], pct(c['f0'] / PROMO['f0'], 1), c['f4'],
               pct(rp['add'], 2), pct(rp['payinit'], 2), pct(rp['paysucc'], 2),
               pct(rp['overall'], 2), dev_diag[dv]])
autowidth(ws, [10, 11, 8, 11, 9, 12, 11, 10, 52]); wrap_all(ws, 3)

ws = wb.create_sheet('日度趋势与事件')
write_title(ws, 'Sheet6 大促周日度趋势与事件标注', 11)
ws.append([])
hdr = ['日期', 'F0商详', 'F1加购', 'F2提交订单', 'F3发起支付', 'F4支付成功',
       '加购率', '发起支付率', '支付成功率', '距周均值', '事件']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in day_rows:
    drr = dict(add=r['f1'] / r['f0'], payinit=r['f3'] / r['f2'], paysucc=r['f4'] / r['f3'])
    ev = '尖峰日+网关降级15分钟' if r['day'] == '11-11二' else ''
    ws.append([r['day'], r['f0'], r['f1'], r['f2'], r['f3'], r['f4'],
               pct(drr['add'], 1), pct(drr['payinit'], 1), pct(drr['paysucc'], 1),
               pp(drr['paysucc'] - week_avg_paysucc, 1), ev])
autowidth(ws, [10, 11, 10, 12, 12, 12, 9, 12, 11, 10, 30]); wrap_all(ws, 3)

ws = wb.create_sheet('环节流失归因')
write_title(ws, 'Sheet7 环节流失归因（绝对量+样本Top原因；样本占比不可外推全量）', 8)
ws.append([])
hdr = ['环节', '流失会话数', '占未支付会话', '样本量/覆盖率', 'Top1原因', 'Top2原因', 'Top3原因', '判定']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i, key in enumerate(LOSS_STAGE_KEYS):
    info = LOSS_REASONS[key]
    top = info['reasons'][:3]
    ws.append([STAGE_NAMES[i], PROMO_LOSS[i], pct(PROMO_LOSS[i] / PROMO_NONPAY, 1),
               f"{info['sample']}/{pct(info['sample'] / PROMO_LOSS[i], 2)}",
               f'{top[0][0]} {top[0][1]}%', f'{top[1][0]} {top[1][1]}%', f'{top[2][0]} {top[2][1]}%',
               judgments[i]])
autowidth(ws, [18, 12, 13, 15, 32, 32, 32, 38]); wrap_all(ws, 3)

ws = wb.create_sheet('瓶颈定位与量化')
write_title(ws, 'Sheet8 瓶颈定位与量化（PW-007/008口径）', 6)
ws.append([])
ws.append(['瓶颈', '环节', '对基线变化', '证据', '量化影响', '结论']); style_header(ws, ws.max_row, 6)
for r in [
    ('瓶颈①（异常型）', '发起支付→支付成功', pp(DELTA_R['paysucc'], 2),
     f"降幅{abs(DELTA_R['paysucc']) * 100:.2f}pp≥3pp阈值；11-11当日{pp(day1111_paysucc_gap, 1)}事件级下探；PC网页与达人直播显著低于均值",
     f'若恢复基线{pct(BASE_R["paysucc"], 2)}≈周增{round(PAY_RESTORE_ORDERS):,}单',
     '支付链路与取消/风控为主因，列P0'),
    ('瓶颈②（关注级）', '提交→发起支付', pp(DELTA_R['payinit'], 2),
     '降幅≥1pp未达3pp；取消重拍/改券凑单占样本30%',
     f'流失{fmt_int(PROMO_LOSS[2])}会话', '凑单与订单失效治理，列P1'),
    ('规模型漏点', '商详→加购', pp(DELTA_R['add'], 2),
     f'绝对流失{fmt_int(PROMO_LOSS[0])}会话为最大，但CVR较基线改善',
     f'加购率+1pp敏感性≈周增{round(ADD_PLUS_1PP):,}单', '持续优化但非异常瓶颈'),
    ('结构性弱点', 'PC网页支付/达人直播支付', '',
     f"PC支付成功率{pct(rates(PROMO_DEV['web'])['paysucc'], 2)}（{pp(rates(PROMO_DEV['web'])['paysucc'] - PROMO_R['paysucc'], 2)}）；达人直播{pct(rates(PROMO_CH['kol'])['paysucc'], 2)}",
     '单元格低于全周均值≥3pp', '设备与渠道专项'),
]:
    ws.append(list(r))
autowidth(ws, [16, 20, 12, 70, 34, 30]); wrap_all(ws, 3)

ws = wb.create_sheet('边界判例与数据质量')
write_title(ws, 'Sheet9 边界判例与数据质量', 5)
ws.append([])
ws.append(['判例ID', '类型', '数量/规模', '处理口径', '漏斗影响']); style_header(ws, ws.max_row, 5)
for r in BOUNDARY_CASES:
    ws.append(list(r))
ws.append(['B-00', '原始会话回勾', RAW_SESSIONS, f'有效{fmt_int(PROMO_TOTAL_F0)}+剔除{fmt_int(EXCLUDED_TOTAL)}=原始{fmt_int(RAW_SESSIONS)}', '勾稽通过'])
autowidth(ws, [9, 24, 12, 70, 44]); wrap_all(ws, 3)

ws = wb.create_sheet('行动建议与监控')
write_title(ws, 'Sheet10 行动建议优先级与监控机制', 6)
ws.append([])
ws.append(['优先级', '行动', '数据依据', '责任方', '时限', '备注']); style_header(ws, ws.max_row, 6)
for r in [
    ('P0', '支付链路专项：11-11网关降级复盘扩容、收银台失败重试与多通道路由', f'支付成功率{pct(PROMO_R["paysucc"], 2)}对基线{pp(DELTA_R["paysucc"], 2)}；恢复基线≈周增{round(PAY_RESTORE_ORDERS):,}单', '商城技术+支付', '黑五前（11-28前）', '最大异常瓶颈'),
    ('P0', 'PC网页支付修复：登录态同步、扫码支付迁移、表单自动填充', f"PC支付成功率{pct(rates(PROMO_DEV['web'])['paysucc'], 2)}，低于移动端{pp(rates(PROMO_DEV['web'])['paysucc'] - rates(PROMO_DEV['mobile'])['paysucc'], 2)}", '商城产品', '2周', '结构弱点'),
    ('P0', '达人直播支付兑现治理：直播间领券→下单→支付链路埋点、限时价锁单机制', f'达人直播支付成功率{pct(rates(PROMO_CH["kol"])["paysucc"], 2)}全渠道最低', '达人运营+CRM', '黑五前', '高加购低兑现'),
    ('P1', '凑单与订单失效治理：结算页券后价/满减进度前置、缺货SKU到货通知替代跳失', f'提交→发起支付{pp(DELTA_R["payinit"], 2)}关注级；取消重拍占样本30%', '商品运营', '2周', '瓶颈②'),
    ('P1', '付费扩量质量回检：黑五前下调低意图人群包，保留再营销高意图流量', f'付费投放整体CVR {pct(rates(PROMO_CH["paid"])["overall"], 2)}低于全店{pct(PROMO_R["overall"], 2)}', '投放团队', '1周', '量大质低'),
    ('P1', '支付失败/超时原因专项治理：银行风控白名单、支付方式推荐、超时关单提醒', '支付失败31%/主动取消23%/不适配17%/超时15%（样本占比）', '支付运营', '2周', '样本归因'),
    ('P2', '固化大促周报机制：7天对7天基线、环节阈值红黄绿灯、边界判例例行披露', '本次11-11事件若无口径会误判为全周恶化', '数据分析组', '常态', '治理机制'),
]:
    ws.append(list(r))
autowidth(ws, [8, 56, 56, 16, 16, 20]); wrap_all(ws, 3)

deliverable_name = '商详到支付全漏斗大促周报.xlsx'
wb.save(os.path.join(DEL, deliverable_name))
print('deliverable done')

# ============ 14. stats.json 留证 ============
def cvt_counts(c):
    return dict(c)


def cvt_rates(c):
    return {k: round(v, 8) for k, v in rates(c).items()}


stats = dict(
    report_date=REPORT_DATE,
    promo_week=PROMO_LABEL,
    base_week=BASE_LABEL,
    obs_window=OBS_WINDOW,
    promo=dict(counts=cvt_counts(PROMO), rates=cvt_rates(PROMO), losses=PROMO_LOSS,
               non_pay=PROMO_NONPAY, gmv=PROMO_GMV, aov_blend=PROMO_AOV_BLEND),
    base=dict(counts=cvt_counts(BASE), rates=cvt_rates(BASE), losses=BASE_LOSS,
              gmv=BASE_GMV, aov_blend=BASE_AOV_BLEND),
    delta_pp={k: round(v * 100, 4) for k, v in DELTA_R.items()},
    channels={
        CHANNEL_NAMES[ch]: dict(
            promo=dict(counts=cvt_counts(PROMO_CH[ch]), rates=cvt_rates(PROMO_CH[ch])),
            base=dict(counts=cvt_counts(BASE_CH[ch]), rates=cvt_rates(BASE_CH[ch])),
            losses=CH_LOSS[ch], aov_promo=PROMO_AOV[ch], aov_base=BASE_AOV[ch])
        for ch in CHANNELS},
    devices={
        DEVICE_NAMES[dv]: dict(
            promo=dict(counts=cvt_counts(PROMO_DEV[dv]), rates=cvt_rates(PROMO_DEV[dv])),
            base=dict(counts=cvt_counts(BASE_DEV[dv]), rates=cvt_rates(BASE_DEV[dv])))
        for dv in ['mobile', 'web']},
    cells_promo=[dict(channel=c['channel'], device=c['device'], counts=cvt_counts(c),
                      rates=cvt_rates(c)) for c in promo_cells],
    cells_base=[dict(channel=c['channel'], device=c['device'], counts=cvt_counts(c),
                     rates=cvt_rates(c)) for c in base_cells],
    daily=[dict(day=r['day'], counts={k: r[k] for k in ['f0', 'f1', 'f2', 'f3', 'f4']},
                paysucc=DAY_PAYSUCC[r['day']]) for r in day_rows],
    day1111_paysucc_gap_pp=day1111_paysucc_gap * 100,
    weak_cells=[dict(channel=CHANNEL_NAMES[w['channel']], device=DEVICE_NAMES[w['device']],
                     flags=[(s, round(g * 100, 4)) for s, g in w['flags']]) for w in weak_cells],
    sensitivity=dict(pay_restore_orders=PAY_RESTORE_ORDERS,
                     add_plus_1pp=ADD_PLUS_1PP, order_plus_1pp=ORDER_PLUS_1PP),
    loss_attribution={k: dict(loss=PROMO_LOSS[i], sample=LOSS_REASONS[k]['sample'],
                              coverage=LOSS_REASONS[k]['sample'] / PROMO_LOSS[i],
                              reasons=LOSS_REASONS[k]['reasons'])
                      for i, k in enumerate(LOSS_STAGE_KEYS)},
    kpi=[dict(metric=x['metric'], value=x['value'], threshold=x['threshold'],
              ok=x['ok'], gap=x['gap']) for x in KPI_ROWS],
    boundary=dict(raw_sessions=RAW_SESSIONS, excluded_total=EXCLUDED_TOTAL,
                  excl=dict(guest=EXCL_GUEST, newuser=EXCL_NEWUSER, bot=EXCL_BOT, cross=EXCL_CROSS),
                  risk_cancel=RISK_CANCEL, presale_deposit=PRESALE_DEPOSIT,
                  gateway_affected=GATEWAY_AFFECTED, late_pay=LATE_PAY,
                  cases=[(b[0], b[1], str(b[2]), b[3], b[4]) for b in BOUNDARY_CASES]),
    assertions='all_passed_in_gen_data',
)
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
