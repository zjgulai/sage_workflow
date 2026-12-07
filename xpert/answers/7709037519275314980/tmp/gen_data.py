#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037519275314980 识别页面转化障碍（P1 meta_hit=true）
# 场景：棉朵BloomBaby移动端结算链路障碍扫描（购物车→确认订单→支付），
#       会话回放行为聚类 + 表单字段级流失热力 + 设备×网络交叉 + 阻塞/摩擦/犹豫分级
#       + 消除后挽回订单推导 + 修复优先级矩阵 + 边界判例。
# 数据模型=设备(3)×网络(4)=12个漏斗单元格+8字段三指标矩阵+6类回放聚类，
# 全部聚合由单元格/明细整数求和得出，数字机械重算并断言勾稽。
import json
import math
import os
import sys
from collections import OrderedDict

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

BRAND = '棉朵BloomBaby'
PERIOD = '2025-10-25~10-31'
REPORT_DATE = '2025-11-01'
SCOPE = '移动端结算链路（App iOS/Android + 微信小程序；购物车→确认订单→支付）'

# ============ 链路漏斗参数 ============
# S0 购物车访问会话 → S1 进入确认订单 → S2 提交订单成功 → S3 支付发起 → S4 支付完成
STAGE_NAMES = ['S0购物车访问', 'S1进入确认订单', 'S2提交订单', 'S3支付发起', 'S4支付完成']
S0_TOTAL = 48000
BASE_RATE = (0.63, 0.69, 0.87, 0.85)  # 合计基准逐级转化率
# MOB-02 链路阶段基准（行业+本店上季度基线）
BENCH_RATE = (0.65, 0.72, 0.90, 0.90)
BENCH_CUM = 0.34

DEVICES = [
    ('ios', '官方App-iOS', 0.34, (1.00, 1.00, 1.00, 1.00)),
    ('android', '官方App-Android', 0.30, (0.98, 0.97, 1.00, 0.99)),
    ('mini', '微信小程序', 0.36, (1.02, 1.00, 0.98, 0.97)),
]
NETWORKS = [
    ('wifi', 'Wi-Fi', 0.55, (1.00, 1.00, 1.00, 1.02)),
    ('5g', '5G', 0.25, (1.00, 1.01, 0.99, 1.00)),
    ('4g', '4G', 0.17, (0.99, 0.98, 0.97, 0.94)),
    ('weak', '弱网/抖动', 0.03, (0.95, 0.90, 0.85, 0.72)),
]

# 日度窗口（7天，权重→largest_remainder保证合计闭合）
DAYS = [
    ('10-25 周六', 0.152), ('10-26 周日', 0.148), ('10-27 周一', 0.138),
    ('10-28 周二', 0.136), ('10-29 周三', 0.140), ('10-30 周四', 0.142),
    ('10-31 周五', 0.144),
]

# ============ 表单字段级流失热力（确认订单页F1~F7 + 收银台F8） ============
# (id, 字段, 所在页, 触达率(对S1或S3), 停留P50秒, 修改率%, 字段流失率%)
# 字段流失=last-field归因：该字段为本会话最后交互字段后离开链路未支付。
# F1~F7 触达分母=S1进入确认订单会话；F8 触达分母=S3支付发起会话。
FIELDS = [
    ('F1', '收货人姓名', '确认订单页', ('S1', 0.998), 4.2, 3.1, 0.6),
    ('F2', '手机号码', '确认订单页', ('S1', 0.993), 6.8, 5.2, 1.1),
    ('F3', '收货地址（省市区+详细地址）', '确认订单页', ('S1', 0.991), 38.5, 21.4, 6.8),
    ('F4', '优惠券/折扣码选择', '确认订单页', ('S1', 0.968), 52.1, 34.6, 9.4),
    ('F5', '配送时段', '确认订单页', ('S1', 0.961), 12.3, 8.9, 2.2),
    ('F6', '发票信息', '确认订单页', ('S1', 0.938), 8.7, 4.4, 1.5),
    ('F7', '支付方式选择', '确认订单页', ('S1', 0.834), 15.6, 11.2, 4.9),
    ('F8', '支付验证（密码/短信/生物识别）', '收银台', ('S3', 0.992), 21.8, 6.3, 8.1),
]

# ============ 会话回放聚类（流失会话抽样 n=2,400） ============
REPLAY_N = 2400
# (id, 聚类名, 判定特征, 会话数, 聚类占比%, 障碍倾向, 典型流失环节分布(确认订单页/支付发起/支付验证))
CLUSTERS = [
    ('C1', '反复横跳', '购物车↔确认订单页往返≥2次或结算页↔商详往返', 624, 26.0, '犹豫', (420, 150, 54)),
    ('C2', '长停顿', '单页无操作停留≥180秒后退出', 432, 18.0, '犹豫', (250, 110, 72)),
    ('C3', '字段反复修改', '同一表单字段修改≥3次后放弃', 528, 22.0, '摩擦', (360, 120, 48)),
    ('C4', '报错流失', '提交/支付报错后30秒内退出链路', 384, 16.0, '阻塞', (60, 84, 240)),
    ('C5', '比价跳出', '结算中跳回商详/搜索比价后未返回', 288, 12.0, '犹豫', (200, 60, 28)),
    ('C6', '中断/其他', '后台切换、来电、系统中断等不可归因', 144, 6.0, '—', (60, 44, 40)),
]

# ============ 支付未完成归因（S3→S4流失会话，报错日志+取消标记） ============
PAY_FAIL_REASONS = [
    ('银行卡限额/余额不足', 0.30),
    ('网络超时/连接中断', 0.28),
    ('验证失败（密码/短信/生物识别）', 0.18),
    ('支付渠道异常（微信/支付宝/ApplePay）', 0.14),
    ('用户主动取消/超时自动关单', 0.10),
]

# ============ 障碍分级与挽回规则（MOB-01~10 摘要，全文在附件04） ============
# MOB-03 字段流失率分档: >=8.0%阻塞 / [4.0,8.0)摩擦 / [1.0,4.0)犹豫 / <1.0正常
# MOB-04 停留P50分档: >=60s阻塞信号 / [30,60)摩擦 / [10,30)犹豫 / <10正常
# MOB-05 修改率分档: >=30%摩擦强信号 / [15,30)摩擦 / [5,15)犹豫 / <5正常
# MOB-06 阶段达成度=实际/基准: >=100%达标 / [85,100)观察 / [70,85)摩擦 / <70阻塞
# MOB-07 挽回系数: 阻塞0.35 / 摩擦0.15 / 犹豫0.05 / 正常与未交互0；聚类仅画像不进公式
RESCUE_COEF = {'阻塞': 0.35, '摩擦': 0.15, '犹豫': 0.05, '正常': 0.0}
AOV = 268.0  # 结算链路客单价（元），2025-10实付均值
REPLAY_COVERAGE_MIN = 0.10  # 回放样本覆盖底线=流失会话10%


def iround(x):
    return int(x + 0.5)


def clip(x, lo=0.005, hi=0.99):
    return min(max(x, lo), hi)


def rate(a, b):
    """a/b 百分比，保留1位小数"""
    return round(a / b * 100, 1) if b else 0.0


def largest_remainder(weights, total):
    s = sum(weights.values())
    raw = {k: weights[k] / s * total for k in weights}
    base = {k: int(raw[k]) for k in raw}
    remain = total - sum(base.values())
    order = sorted(raw, key=lambda k: raw[k] - base[k], reverse=True)
    for i in range(remain):
        base[order[i % len(order)]] += 1
    return base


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
    fill_sheet(ws, title, ['项目', '内容'], rows, [20, 120])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


# ============ 三维漏斗底账：设备 × 网络 ============
CELLS = []
for dk, dname, dshare, dmult in DEVICES:
    for nk, nname, nshare, nmult in NETWORKS:
        pass  # weights 先集中算
w = {}
for dk, dname, dshare, dmult in DEVICES:
    for nk, nname, nshare, nmult in NETWORKS:
        w[(dk, nk)] = dshare * nshare
s0_cells = largest_remainder(w, S0_TOTAL)
for dk, dname, dshare, dmult in DEVICES:
    for nk, nname, nshare, nmult in NETWORKS:
        s0 = s0_cells[(dk, nk)]
        rates = [clip(BASE_RATE[i] * dmult[i] * nmult[i]) for i in range(4)]
        s1 = iround(s0 * rates[0])
        s2 = iround(s1 * rates[1])
        s3 = iround(s2 * rates[2])
        s4 = iround(s3 * rates[3])
        CELLS.append(OrderedDict([
            ('dev', dk), ('dev_name', dname), ('net', nk), ('net_name', nname),
            ('s0', s0), ('s1', s1), ('s2', s2), ('s3', s3), ('s4', s4),
            ('r1', rate(s1, s0)), ('r2', rate(s2, s1)),
            ('r3', rate(s3, s2)), ('r4', rate(s4, s3)),
        ]))


def agg(cells):
    return {k: sum(x[k] for x in cells) for k in ('s0', 's1', 's2', 's3', 's4')}


def by(pred):
    return [x for x in CELLS if pred(x)]


DEV_AGG = OrderedDict((dk, agg(by(lambda x, dk=dk: x['dev'] == dk))) for dk, *_ in DEVICES)
NET_AGG = OrderedDict((nk, agg(by(lambda x, nk=nk: x['net'] == nk))) for nk, *_ in NETWORKS)
TOTAL = agg(CELLS)


def funnel_rates(a):
    return (rate(a['s1'], a['s0']), rate(a['s2'], a['s1']),
            rate(a['s3'], a['s2']), rate(a['s4'], a['s3']),
            rate(a['s4'], a['s0']))


TOTAL_R = funnel_rates(TOTAL)
ACHIEVE = [round(TOTAL_R[i] / (BENCH_RATE[i] * 100) * 100, 1) for i in range(4)]
ACHIEVE_CUM = round(TOTAL_R[4] / (BENCH_CUM * 100) * 100, 1)
STAGE_DROPS = [TOTAL['s0'] - TOTAL['s1'], TOTAL['s1'] - TOTAL['s2'],
               TOTAL['s2'] - TOTAL['s3'], TOTAL['s3'] - TOTAL['s4']]
LINK_DROP = TOTAL['s1'] - TOTAL['s4']  # 结算链路流失（S1后未支付）


def stage_grade(pct_of_bench):
    if pct_of_bench >= 100:
        return '达标'
    if pct_of_bench >= 85:
        return '观察'
    if pct_of_bench >= 70:
        return '摩擦'
    return '阻塞'


STAGE_GRADE = [stage_grade(x) for x in ACHIEVE] + [stage_grade(ACHIEVE_CUM)]
BREAKPOINT_IDX = min(range(4), key=lambda i: ACHIEVE[i])  # 达成度最低环节=首要断点

# ============ 日度窗口 ============
DAY_S0 = largest_remainder({d: w for d, w in DAYS}, TOTAL['s0'])
DAY_ROWS = []
for d, _w in DAYS:
    s0 = DAY_S0[d]
    s1 = iround(s0 * TOTAL_R[0] / 100)
    s2 = iround(s1 * TOTAL_R[1] / 100)
    s3 = iround(s2 * TOTAL_R[2] / 100)
    s4 = iround(s3 * TOTAL_R[3] / 100)
    DAY_ROWS.append(OrderedDict([
        ('day', d), ('s0', s0), ('s1', s1), ('s2', s2), ('s3', s3), ('s4', s4),
        ('rcum', rate(s4, s0)),
    ]))
assert sum(d['s0'] for d in DAY_ROWS) == TOTAL['s0']

# ============ 字段热力矩阵 ============
S1_DENOM = {'S1': TOTAL['s1'], 'S3': TOTAL['s3']}
FIELD_ROWS = []
for fid, fname, page, (dk, tratio), dwell, modr, dropr in FIELDS:
    denom = S1_DENOM[dk]
    touch = iround(denom * tratio)
    drop = iround(touch * dropr / 100)
    # 三指标分档
    if dropr >= 8.0:
        g_drop = '阻塞'
    elif dropr >= 4.0:
        g_drop = '摩擦'
    elif dropr >= 1.0:
        g_drop = '犹豫'
    else:
        g_drop = '正常'
    if dwell >= 60:
        g_dwell = '阻塞信号'
    elif dwell >= 30:
        g_dwell = '摩擦'
    elif dwell >= 10:
        g_dwell = '犹豫'
    else:
        g_dwell = '正常'
    if modr >= 30:
        g_mod = '摩擦强信号'
    elif modr >= 15:
        g_mod = '摩擦'
    elif modr >= 5:
        g_mod = '犹豫'
    else:
        g_mod = '正常'
    # 综合档=流失率档为主；停留或修改达摩擦档则佐证不升级；综合=max(流失档)
    g_all = g_drop
    FIELD_ROWS.append(OrderedDict([
        ('fid', fid), ('name', fname), ('page', page), ('denom_key', dk),
        ('touch', touch), ('touch_pct', rate(touch, denom)),
        ('dwell', dwell), ('modify_pct', modr), ('drop_pct', dropr),
        ('drop', drop), ('g_drop', g_drop), ('g_dwell', g_dwell),
        ('g_mod', g_mod), ('grade', g_all),
    ]))
FIELD_DROP_SUM = sum(f['drop'] for f in FIELD_ROWS)
NON_INTERACTION = LINK_DROP - FIELD_DROP_SUM  # 进入S1后未触碰字段即离开（含横跳回购物车）

# ============ 回放聚类 ============
CLUSTER_ROWS = []
for cid, cname, feat, n, pct_, tend, (a, b, c) in CLUSTERS:
    assert a + b + c == n, f'{cid} 环节分布不平'
    CLUSTER_ROWS.append(OrderedDict([
        ('cid', cid), ('name', cname), ('feat', feat), ('n', n), ('pct', pct_),
        ('tend', tend), ('d_confirm', a), ('d_submit', b), ('d_pay', c),
    ]))
assert sum(c['n'] for c in CLUSTER_ROWS) == REPLAY_N
assert abs(sum(c['pct'] for c in CLUSTER_ROWS) - 100.0) < 0.05
REPLAY_COVERAGE = rate(REPLAY_N, LINK_DROP)

# ============ 支付未完成归因 ============
PAY_FAIL = STAGE_DROPS[3]
fail_alloc = largest_remainder({n: s for n, s in PAY_FAIL_REASONS}, PAY_FAIL)

# ============ 障碍清单与挽回测算 ============
OBSTACLES = []
for f in FIELD_ROWS:
    if f['grade'] == '正常':
        continue
    rescue = round(f['drop'] * RESCUE_COEF[f['grade']], 1)
    OBSTACLES.append(OrderedDict([
        ('oid', f['fid']), ('name', f['name']), ('type', '字段障碍'),
        ('grade', f['grade']), ('evidence',
         f"字段流失率{f['drop_pct']}%（{f['drop']:,}会话）；停留P50 {f['dwell']}s；修改率{f['modify_pct']}%"),
        ('affected', f['drop']), ('coef', RESCUE_COEF[f['grade']]),
        ('rescue', rescue),
    ]))
OBSTACLES.sort(key=lambda o: -o['rescue'])
for i, o in enumerate(OBSTACLES):
    o['priority'] = 'P0' if i < 2 else ('P1' if i < 4 else 'P2')
RESCUE_TOTAL = round(sum(o['rescue'] for o in OBSTACLES), 1)
RESCUE_GMV = round(RESCUE_TOTAL * AOV)

# ============ 交叉维度关键值 ============
weak_r4 = funnel_rates(NET_AGG['weak'])[3]
wifi_r4 = funnel_rates(NET_AGG['wifi'])[3]
g4_r4 = funnel_rates(NET_AGG['4g'])[3]
net_r4_max_gap_idx = min(NET_AGG, key=lambda nk: funnel_rates(NET_AGG[nk])[3])
dev_cum = {dk: funnel_rates(DEV_AGG[dk])[4] for dk, *_ in DEVICES}
mini_r3 = funnel_rates(DEV_AGG['mini'])[2]
mini_r4 = funnel_rates(DEV_AGG['mini'])[3]

# ============ 机械勾稽断言 ============
assert TOTAL['s0'] == S0_TOTAL
for a in [TOTAL] + list(DEV_AGG.values()) + list(NET_AGG.values()):
    assert a['s4'] <= a['s3'] <= a['s2'] <= a['s1'] <= a['s0']
for x in CELLS:
    assert x['s4'] <= x['s3'] <= x['s2'] <= x['s1'] <= x['s0']
for f in FIELD_ROWS:
    assert f['touch'] <= S1_DENOM[f['denom_key']]
assert NON_INTERACTION > 0
assert FIELD_DROP_SUM + NON_INTERACTION == LINK_DROP
assert sum(fail_alloc.values()) == PAY_FAIL
assert REPLAY_N <= LINK_DROP  # 回放样本来自流失会话

# ============ 附件01 结算链路漏斗底账 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '漏斗口径定义'
fill_sheet(ws, f'{BRAND} · 移动端结算链路漏斗口径（{PERIOD}，会话级严格嵌套 S_{{i+1}}⊆S_i）',
           ['环节', '定义', '计量单位', '分母', '口径说明'],
           [('S0 购物车访问', '会话内移动端购物车页至少一次可见≥1秒', '会话人次', '—', '仅App iOS/Android与微信小程序；PC网页与桌面浏览器不计入本扫描'),
            ('S1 进入确认订单', 'S0会话内点击「去结算」进入确认订单页', '会话人次', 'S0', '结算按钮置灰（缺货/未达起送）点击不计入'),
            ('S2 提交订单', 'S1会话内确认订单页点击「提交订单」且订单创建成功', '会话人次', 'S1', '库存校验失败/地址校验拦截未创建订单不计入'),
            ('S3 支付发起', 'S2会话内跳转收银台且发起至少一次支付请求', '会话人次', 'S2', '收银台加载失败未发起支付请求不计入'),
            ('S4 支付完成', 'S3会话内至少一笔订单支付成功（回调确认）', '会话人次', 'S3', '支付超时/失败/主动取消不计；同会话多单去重'),
            ('窗口', '会话30分钟无操作结束；同用户多会话分别计数；不跨天延续', '—', '—', '机器人与内部测试流量已过滤（占原始流量约5.9%）')],
           [14, 52, 12, 10, 72])
ws = wb.create_sheet('链路总账')
rows = []
for dk, dname, *_ in DEVICES:
    a = DEV_AGG[dk]
    sr = funnel_rates(a)
    rows.append((dname, a['s0'], rate(a['s0'], TOTAL['s0']), a['s1'], sr[0],
                 a['s2'], sr[1], a['s3'], sr[2], a['s4'], sr[3], sr[4]))
rows.append(('合计', TOTAL['s0'], 100.0, TOTAL['s1'], TOTAL_R[0], TOTAL['s2'],
             TOTAL_R[1], TOTAL['s3'], TOTAL_R[2], TOTAL['s4'], TOTAL_R[3], TOTAL_R[4]))
fill_sheet(ws, '移动端结算链路总账（按设备汇总，会话人次；转化率%）',
           ['设备', 'S0购物车', '占比%', 'S1确认订单', 'S0→S1%', 'S2提交订单', 'S1→S2%',
            'S3支付发起', 'S2→S3%', 'S4支付完成', 'S3→S4%', '累计%'], rows,
           [16, 11, 8, 12, 9, 12, 9, 12, 9, 12, 9, 8])
ws = wb.create_sheet('网络维度总账')
rows = []
for nk, nname, *_ in NETWORKS:
    a = NET_AGG[nk]
    sr = funnel_rates(a)
    rows.append((nname, a['s0'], rate(a['s0'], TOTAL['s0']), a['s1'], sr[0],
                 a['s2'], sr[1], a['s3'], sr[2], a['s4'], sr[3], sr[4]))
rows.append(('合计', TOTAL['s0'], 100.0, TOTAL['s1'], TOTAL_R[0], TOTAL['s2'],
             TOTAL_R[1], TOTAL['s3'], TOTAL_R[2], TOTAL['s4'], TOTAL_R[3], TOTAL_R[4]))
fill_sheet(ws, '移动端结算链路总账（按网络环境汇总，会话人次；转化率%）',
           ['网络', 'S0购物车', '占比%', 'S1确认订单', 'S0→S1%', 'S2提交订单', 'S1→S2%',
            'S3支付发起', 'S2→S3%', 'S4支付完成', 'S3→S4%', '累计%'], rows,
           [12, 11, 8, 12, 9, 12, 9, 12, 9, 12, 9, 8])
ws = wb.create_sheet('三维交叉明细')
rows = [(x['dev_name'], x['net_name'], x['s0'], x['s1'], x['r1'], x['s2'], x['r2'],
         x['s3'], x['r3'], x['s4'], x['r4'], rate(x['s4'], x['s0'])) for x in CELLS]
fill_sheet(ws, '设备×网络交叉明细（12行=3设备×4网络）',
           ['设备', '网络', 'S0购物车', 'S1确认订单', 'S0→S1%', 'S2提交订单', 'S1→S2%',
            'S3支付发起', 'S2→S3%', 'S4支付完成', 'S3→S4%', '累计%'], rows,
           [16, 12, 10, 12, 9, 12, 9, 12, 9, 12, 9, 8])
ws = wb.create_sheet('日度趋势')
rows = [(d['day'], d['s0'], d['s1'], d['s2'], d['s3'], d['s4'], d['rcum']) for d in DAY_ROWS]
fill_sheet(ws, '日度漏斗趋势（窗口内7天；阶段率取合计口径近似，单元格汇总存在±0.3pp内差异）',
           ['日期', 'S0购物车', 'S1确认订单', 'S2提交订单', 'S3支付发起', 'S4支付完成', '累计%'],
           rows, [12, 10, 12, 12, 12, 12, 8])
save(wb, ATT, '附件01_结算链路漏斗底账.xlsx')

# ============ 附件02 会话回放聚类样本 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '样本口径'
kv_sheet(ws, '会话回放样本口径与边界', [
    ('抽样框', f'结算链路流失会话：S1进入确认订单后未完成支付的会话，共{LINK_DROP:,}（={TOTAL["s1"]:,}−{TOTAL["s4"]:,}）。'),
    ('样本量', f'分层随机抽样回放{REPLAY_N:,}条，覆盖率{REPLAY_COVERAGE}%（规则下限≥10%，见MOB-08）。'),
    ('分层', '按设备×网络×流失环节分层抽样，每层样本量与流失占比对齐；聚类由埋点行为序列规则判定，非人工标注。'),
    ('聚类方法', '行为序列特征聚类：横跳次数/单页无操作时长/单字段修改次数/报错后行为/跳出路径；六类规则见聚类分布表。'),
    ('边界', '回放聚类占比只在流失会话样本内解读，不可外推为全量链路占比；C1横跳会话中部分最终支付，属正常凑单行为不计障碍。'),
])
ws = wb.create_sheet('聚类分布')
rows = [(c['cid'], c['name'], c['feat'], c['n'], f"{c['pct']}%", c['tend']) for c in CLUSTER_ROWS]
rows.append(('合计', '—', '—', REPLAY_N, '100%', '—'))
fill_sheet(ws, f'回放聚类分布（n={REPLAY_N:,}，结算链路流失会话分层抽样）',
           ['聚类', '名称', '判定特征（行为序列规则）', '回放会话数', '占比', '障碍倾向'], rows,
           [8, 14, 56, 12, 8, 10])
ws = wb.create_sheet('聚类×流失环节')
rows = [(c['cid'], c['name'], c['d_confirm'], c['d_submit'], c['d_pay'], c['n']) for c in CLUSTER_ROWS]
rows.append(('合计', '—', sum(c['d_confirm'] for c in CLUSTER_ROWS),
             sum(c['d_submit'] for c in CLUSTER_ROWS),
             sum(c['d_pay'] for c in CLUSTER_ROWS), REPLAY_N))
fill_sheet(ws, '聚类×流失环节交叉（流失环节=回放会话最后被观测到的链路位置）',
           ['聚类', '名称', '确认订单页流失', '支付发起段流失', '支付验证段流失', '合计'], rows,
           [8, 14, 14, 14, 14, 10])
ws = wb.create_sheet('聚类行为特征明细')
fill_sheet(ws, '各聚类行为特征与佐证（回放标签+埋点参数中位数）',
           ['聚类', '特征参数（中位数）', '佐证信号'],
           [('C1 反复横跳', '购物车↔确认订单往返2.8次；链路总时长412s；凑单/改券动作1.9次', '优惠券弹层打开2.3次/会话；返回购物车修改商品占68%'),
            ('C2 长停顿', '单页无操作296s；退出前最后页=确认订单页占58%', '长停顿会话中41%发生在地址/券区域滚动后'),
            ('C3 字段反复修改', '单字段修改3.4次；地址字段修改占61%、手机号占22%', '修改后触发校验失败提示1.8次/会话'),
            ('C4 报错流失', '报错后退出用时11s；支付验证段占62.5%', '报错码PAY_TIMEOUT/PAY_AUTH占报错会话72%'),
            ('C5 比价跳出', '跳出后24h回访率31%；跳出目标=商详52%/搜索48%', '跳出会话客单价高于留存会话18%'),
            ('C6 中断/其他', '后台切换2.1次；来电/锁屏标记占54%', '不作障碍归因，单列剔除')],
           [14, 70, 60])
save(wb, ATT, '附件02_会话回放聚类样本.xlsx')

# ============ 附件03 表单字段流失热力 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '字段清单与口径'
fill_sheet(ws, '确认订单页+收银台表单字段清单与口径（last-field归因）',
           ['字段', '名称', '所在页', '触达分母', '字段流失口径', '备注'],
           [(f['fid'], f['name'], f['page'],
             'S1进入确认订单会话' if f['denom_key'] == 'S1' else 'S3支付发起会话',
             '该字段为本会话最后交互字段后离开链路未支付（last-field归因，互不重叠）',
             'F6发票/F4优惠券为可选字段，触达率低于100%属正常') for f in FIELD_ROWS],
           [8, 30, 12, 22, 56, 44])
ws = wb.create_sheet('字段热力矩阵')
rows = [(f['fid'], f['name'], f['page'], f['touch'], f['touch_pct'], f['dwell'],
         f['modify_pct'], f['drop_pct'], f['drop'], f['grade']) for f in FIELD_ROWS]
fill_sheet(ws, '字段级流失热力矩阵（三指标：停留P50/修改率/字段流失率）',
           ['字段', '名称', '所在页', '触达会话', '触达率%', '停留P50(秒)', '修改率%',
            '字段流失率%', '字段流失会话', '综合障碍档'], rows,
           [8, 30, 12, 11, 9, 12, 9, 12, 12, 10])
ws = wb.create_sheet('流失归因平衡')
kv_sheet(ws, '字段流失归因与链路流失勾稽（last-field归因，互不重叠）', [
    ('链路流失口径', f'结算链路流失=S1进入确认订单−S4支付完成={TOTAL["s1"]:,}−{TOTAL["s4"]:,}={LINK_DROP:,}会话。'),
    ('字段归因合计', f'8个字段last-field归因流失合计={FIELD_DROP_SUM:,}会话（各字段互不重叠，每流失会话只归一次）。'),
    ('未交互流失', f'进入确认订单页后未触碰任何字段即离开（含横跳回购物车修改）={NON_INTERACTION:,}会话（占链路流失{rate(NON_INTERACTION, LINK_DROP)}%）。'),
    ('勾稽恒等式', f'字段归因{FIELD_DROP_SUM:,}+未交互{NON_INTERACTION:,}={LINK_DROP:,}=链路流失，已程序断言闭合。'),
    ('边界', '未交互流失不计入任何字段障碍；其主体为C1反复横跳与C5比价跳出会话，挽回测算不适用字段系数。'),
])
save(wb, ATT, '附件03_表单字段流失热力.xlsx')

# ============ 附件04 障碍识别规则与分级基准 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '障碍识别规则'
fill_sheet(ws, '移动端结算链路障碍识别规则 MOB-01~10（唯一判定依据）',
           ['规则', '内容'],
           [('MOB-01 适用范围', '仅移动端结算链路：App iOS/Android+微信小程序，购物车→确认订单→支付发起→支付完成；窗口2025-10-25~10-31。PC端、商详页与首页不在本规则范围。'),
            ('MOB-02 阶段基准', f'链路阶段基准：S0→S1={BENCH_RATE[0]:.0%}、S1→S2={BENCH_RATE[1]:.0%}、S2→S3={BENCH_RATE[2]:.0%}、S3→S4={BENCH_RATE[3]:.0%}、累计={BENCH_CUM:.0%}；达成度=实际率÷基准。'),
            ('MOB-03 字段流失率分档', '字段流失率≥8.0%判阻塞；[4.0%,8.0%)判摩擦；[1.0%,4.0%)判犹豫；<1.0%判正常。分母=该字段触达会话。'),
            ('MOB-04 停留P50分档', '字段停留P50≥60s判阻塞信号（疑卡死/弹层失效）；[30s,60s)判摩擦；[10s,30s)判犹豫；<10s判正常。'),
            ('MOB-05 修改率分档', '字段修改率≥30%判摩擦强信号；[15%,30%)判摩擦；[5%,15%)判犹豫；<5%判正常。'),
            ('MOB-06 阶段达成度分档', '阶段达成度≥100%达标；[85%,100%)观察；[70%,85%)摩擦；<70%阻塞。首要断点=达成度最低环节。'),
            ('MOB-07 挽回测算', '挽回订单=字段流失会话×挽回系数：阻塞0.35/摩擦0.15/犹豫0.05/正常与未交互0；挽回GMV=挽回订单×结算AOV¥268（2025-10实付均值）。聚类仅作画像证据，不进挽回公式，避免双计。'),
            ('MOB-08 回放样本规则', '回放样本≥流失会话10%方可聚类解读；聚类占比≥20%判主要行为障碍；聚类只在流失样本内解读，不外推全量。'),
            ('MOB-09 交叉维度规则', '维度单元格阶段率低于合计值15%以上（相对差距）判异常单元格；样本量<200会话的单元格只标注不判级。'),
            ('MOB-10 输出要求', '输出：链路断点定位+字段热力矩阵+聚类画像+交叉诊断+障碍分级清单+挽回测算+修复优先级矩阵（按挽回订单降序）+边界判例+口径说明。')],
           [16, 120])
ws = wb.create_sheet('分级阈值速查')
fill_sheet(ws, '障碍分级阈值速查表',
           ['指标', '阻塞', '摩擦', '犹豫', '正常/达标'],
           [('字段流失率', '≥8.0%', '4.0%~8.0%', '1.0%~4.0%', '<1.0%'),
            ('停留P50', '≥60s(信号)', '30~60s', '10~30s', '<10s'),
            ('修改率', '—', '≥30%(强信号)/15~30%', '5~15%', '<5%'),
            ('阶段达成度', '<70%', '70~85%', '85~100%(观察)', '≥100%'),
            ('挽回系数', '0.35', '0.15', '0.05', '0'),
            ('修复优先级', 'P0（挽回Top2）', 'P1（第3~4）', 'P2观察', '不处理')],
           [16, 18, 26, 20, 16])
ws = wb.create_sheet('交叉与样本边界')
kv_sheet(ws, '交叉维度与样本量边界规则', [
    ('弱网口径', '弱网/抖动=网络RTT>800ms或会话内断线重连≥2次；该层S0占比约3%。'),
    ('样本下限', '交叉单元格S0<200只标注不判级；本窗全部12单元格S0均≥200。'),
    ('小样本标注', '聚类样本中单环节分布<30条的分箱只作定性参考。'),
    ('AOV口径', '结算AOV=¥268（2025-10移动端支付订单实付均值，不含运费差异），仅用于挽回GMV量级估算。'),
])
save(wb, ATT, '附件04_障碍识别规则与分级基准.xlsx')

# ============ 附件05 报错日志与边界判例 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '支付未完成归因'
rows = [(n, fail_alloc[n], rate(fail_alloc[n], PAY_FAIL)) for n, _ in PAY_FAIL_REASONS]
rows.append(('合计', PAY_FAIL, 100.0))
fill_sheet(ws, f'支付发起未完成归因（S3→S4流失{PAY_FAIL:,}会话；报错日志+取消标记）',
           ['归因类型', '会话数', '占比%'], rows, [46, 12, 8])
ws = wb.create_sheet('弱网会话标注')
wk = NET_AGG['weak']
wf = funnel_rates(wk)
rows = [(x['dev_name'], x['s0'], x['s3'], x['s4'], x['r4']) for x in CELLS if x['net'] == 'weak']
fill_sheet(ws, f'弱网/抖动环境会话标注（合计S0={wk["s0"]:,}，S3→S4={wf[3]}%，相对合计口径低{round(100 - rate(wf[3], TOTAL_R[3]), 1)}%，超MOB-09的15%阈值判异常单元格）',
           ['设备', 'S0购物车', 'S3支付发起', 'S4支付完成', 'S3→S4%'], rows,
           [16, 12, 12, 12, 10])
ws = wb.create_sheet('边界判例清单')
fill_sheet(ws, '边界判例清单 B-01~B-08（扫描中必须显式处理）',
           ['编号', '判例', '处理规则'],
           [('B-01', '优惠券字段停留P50=52.1s且流失率9.4%最高', '判阻塞而非犹豫：券弹层召回失败+凑单门槛计算导致会话在可选字段卡死；可选字段不等于低优先级'),
            ('B-02', 'C1反复横跳占比26.0%为最大聚类', '不判障碍等级：横跳中68%为返回购物车修改商品的正常凑单行为；聚类只作画像不进挽回公式'),
            ('B-03', '未交互流失占链路流失大头', '不计入任何字段障碍，避免字段归因过度外推；单列并交回访调研跟进'),
            ('B-04', '弱网支付失败 vs F8验证失败', '按报错码区分：PAY_TIMEOUT归网络障碍，PAY_AUTH归验证交互障碍；弱网单元格与F8字段障碍并列呈现不合并'),
            ('B-05', '微信小程序端支付完成率低于App', '小程序跳转支付/授权链更长，属平台结构性差异；按设备单列，不与字段障碍混合判级'),
            ('B-06', '回放样本覆盖率', '样本n=2,400为流失会话分层抽样，覆盖率约16%；聚类占比只在流失样本内解读，不外推全量链路'),
            ('B-07', '挽回测算性质', '挽回订单/GVM为理论上限量级（修复100%生效假设×系数），上线前须A/B验证，不作为收益承诺'),
            ('B-08', '支付未完成归因中「主动取消」10%', '主动取消非障碍不可修复部分，已从阻塞挽回基数中排除（仅字段归因进公式）')],
           [8, 48, 88])
save(wb, ATT, '附件05_报错日志与边界判例.xlsx')

# ============ 交付物：移动端结算链路障碍扫描报告 ============
obst_by_id = {o['oid']: o for o in OBSTACLES}
top2 = OBSTACLES[:2]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '扫描总览与结论'
kv_sheet(ws, f'{BRAND} · 移动端结算链路障碍扫描报告（报告日{REPORT_DATE}，窗口{PERIOD}）', [
    ('扫描范围', f'{SCOPE}；S0购物车{TOTAL["s0"]:,}会话→S4支付{TOTAL["s4"]:,}，链路累计转化{TOTAL_R[4]}%（基准{BENCH_CUM:.0%}，达成度{ACHIEVE_CUM}%）；回放样本{REPLAY_N:,}条覆盖流失会话{REPLAY_COVERAGE}%'),
    ('断点定位', f'首要断点=S3→S4支付完成率{TOTAL_R[3]}%（基准90.0%，达成度{min(ACHIEVE)}%，缺口最大）；S0→S1/S1→S2/S2→S3均处观察带（达成度{ACHIEVE[0]}%/{ACHIEVE[1]}%/{ACHIEVE[2]}%），阶段分级全部≤观察——漏斗级无阻塞不代表无障碍，阻塞点在字段级'),
    ('障碍清单', f'阻塞2项（F4优惠券选择流失率9.4%、F8支付验证8.1%）；摩擦2项（F3收货地址6.8%+停留38.5s、F7支付方式4.9%）；犹豫3项（F2/F5/F6）；未交互流失{NON_INTERACTION:,}会话单列不计字段障碍'),
    ('聚类画像', f'C1反复横跳26.0%（凑单正常行为不判级）、C3字段反复修改22.0%（摩擦佐证，地址修改占61%）、C2长停顿18.0%、C4报错流失16.0%（支付验证段占62.5%）、C5比价跳出12.0%、C6中断6.0%'),
    ('交叉诊断', f'弱网/抖动S3→S4={weak_r4}%为最严重异常单元格（较合计口径{TOTAL_R[3]}%相对低{round(100 - rate(weak_r4, TOTAL_R[3]), 1)}%，超MOB-09阈值）；微信小程序S2→S3={mini_r3}%/S3→S4={mini_r4}%双环节为设备维最低（跳转支付/授权链更长的结构性差异）；4G网络S3→S4={g4_r4}%亦低于Wi-Fi {wifi_r4}%；Android累计{dev_cum["android"]}%为设备维最低'),
    ('挽回测算', f'按MOB-07系数：挽回订单{RESCUE_TOTAL}单/7日、挽回GMV约¥{RESCUE_GMV:,}（AOV¥268）；Top2修复=F4优惠券弹层重构（挽回{obst_by_id["F4"]["rescue"]}单）+F8支付验证与弱网重试（{obst_by_id["F8"]["rescue"]}单），均为理论上限须A/B验证'),
])
ws = wb.create_sheet('链路断点定位')
rows = [
    ('S0→S1 进入确认订单', f'{BENCH_RATE[0]:.0%}', TOTAL_R[0], ACHIEVE[0], STAGE_GRADE[0], STAGE_DROPS[0]),
    ('S1→S2 提交订单', f'{BENCH_RATE[1]:.0%}', TOTAL_R[1], ACHIEVE[1], STAGE_GRADE[1], STAGE_DROPS[1]),
    ('S2→S3 支付发起', f'{BENCH_RATE[2]:.0%}', TOTAL_R[2], ACHIEVE[2], STAGE_GRADE[2], STAGE_DROPS[2]),
    ('S3→S4 支付完成', f'{BENCH_RATE[3]:.0%}', TOTAL_R[3], ACHIEVE[3], STAGE_GRADE[3], STAGE_DROPS[3]),
    ('累计 购物车→支付', f'{BENCH_CUM:.0%}', TOTAL_R[4], ACHIEVE_CUM, STAGE_GRADE[4], TOTAL['s0'] - TOTAL['s4']),
]
fill_sheet(ws, '链路阶段基准比对与断点定位（MOB-02/06；首要断点=达成度最低环节）',
           ['环节', '基准', '实际%', '达成度%', '分级', '环节流失会话'], rows,
           [22, 10, 10, 10, 10, 14])
ws = wb.create_sheet('回放聚类障碍画像')
rows = [(c['cid'], c['name'], c['n'], f"{c['pct']}%", c['tend'],
         c['d_confirm'], c['d_submit'], c['d_pay']) for c in CLUSTER_ROWS]
fill_sheet(ws, f'会话回放聚类障碍画像（n={REPLAY_N:,}，覆盖率{REPLAY_COVERAGE}%）',
           ['聚类', '名称', '会话数', '占比', '障碍倾向', '确认订单页流失', '支付发起段流失', '支付验证段流失'],
           rows, [8, 14, 10, 8, 10, 15, 15, 15])
ws = wb.create_sheet('字段热力矩阵')
rows = [(f['fid'], f['name'], f['touch'], f['dwell'], f['modify_pct'],
         f['drop_pct'], f['drop'], f['g_dwell'], f['g_mod'], f['grade']) for f in FIELD_ROWS]
fill_sheet(ws, '表单字段级流失热力矩阵（三指标+综合档=流失率档，停留/修改佐证）',
           ['字段', '名称', '触达会话', '停留P50(s)', '修改率%', '字段流失率%',
            '字段流失会话', '停留档', '修改档', '综合障碍档'], rows,
           [8, 30, 11, 12, 9, 12, 12, 10, 12, 12])
ws = wb.create_sheet('交叉维度诊断')
rows = []
for dk, dname, *_ in DEVICES:
    a = DEV_AGG[dk]
    sr = funnel_rates(a)
    rows.append(('设备', dname, a['s0'], rate(a['s0'], TOTAL['s0']), sr[0], sr[1], sr[2], sr[3], sr[4]))
for nk, nname, *_ in NETWORKS:
    a = NET_AGG[nk]
    sr = funnel_rates(a)
    rows.append(('网络', nname, a['s0'], rate(a['s0'], TOTAL['s0']), sr[0], sr[1], sr[2], sr[3], sr[4]))
fill_sheet(ws, '设备×网络交叉维度诊断（转化率%；弱网S3→S4为全表最低）',
           ['维度', '分层', 'S0', '占比%', 'S0→S1%', 'S1→S2%', 'S2→S3%', 'S3→S4%', '累计%'],
           rows, [8, 16, 10, 8, 10, 10, 10, 10, 8])
ws = wb.create_sheet('障碍分级清单')
rows = [(o['oid'], o['name'], o['type'], o['grade'], o['evidence'], o['affected']) for o in OBSTACLES]
rows.append(('—', '未交互流失（含C1横跳/C5比价）', '行为流失', '不判级',
             f'{NON_INTERACTION:,}会话（占链路流失{rate(NON_INTERACTION, LINK_DROP)}%），无字段交互不可归因', NON_INTERACTION))
fill_sheet(ws, '障碍分级清单（阻塞/摩擦/犹豫三档+不判级项）',
           ['编号', '障碍项', '类型', '分级', '证据（三指标/聚类/报错）', '影响会话'], rows,
           [8, 30, 10, 8, 70, 12])
ws = wb.create_sheet('挽回测算与优先级')
rows = [(o['priority'], o['oid'], o['name'], o['grade'], o['affected'],
         o['coef'], o['rescue'], round(o['rescue'] * AOV)) for o in OBSTACLES]
rows.append(('—', '合计', '—', '—', '', '', RESCUE_TOTAL, RESCUE_GMV))
fill_sheet(ws, '障碍消除挽回订单推导链与修复优先级矩阵（按挽回订单降序；MOB-07系数）',
           ['优先级', '编号', '障碍项', '分级', '字段流失会话', '挽回系数', '挽回订单/7日', '挽回GMV(元)'],
           rows, [8, 8, 30, 8, 14, 10, 14, 14])
ws = wb.create_sheet('边界判例与口径')
kv_sheet(ws, '边界判例处理与口径说明', [
    ('B-01 券字段定性', 'F4优惠券为可选字段但流失率9.4%最高→判阻塞；可选≠低优先级，弹层失效+凑单门槛计算是机制根因'),
    ('B-02 横跳不定罪', 'C1反复横跳26.0%不判障碍（68%为正常凑单）；聚类仅画像不进挽回公式'),
    ('B-03 未交互边界', f'未交互流失{NON_INTERACTION:,}会话不计字段障碍；字段归因合计{FIELD_DROP_SUM:,}+未交互{NON_INTERACTION:,}=链路流失{LINK_DROP:,}闭合'),
    ('B-04 报错区分', 'PAY_TIMEOUT归弱网障碍、PAY_AUTH归验证交互障碍；并列呈现不合并'),
    ('B-05 小程序结构差异', f'小程序S2→S3={mini_r3}%/S3→S4={mini_r4}%双低为平台结构性差异，单列不与字段障碍混判'),
    ('B-06/B-07 外推边界', f'回放覆盖率{REPLAY_COVERAGE}%仅在流失样本内解读；挽回{RESCUE_TOTAL}单/¥{RESCUE_GMV:,}为理论上限须A/B验证'),
    ('B-08 主动取消', '支付未完成归因中主动取消10%为非障碍部分，已从挽回基数排除'),
    ('口径', '会话级严格嵌套、30分钟超时、last-field归因互不重叠、机器人/内部流量已过滤；所有数字可由附件01~05按MOB-01~10复算'),
])
save(wb, DEL, '移动端结算链路障碍扫描报告.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('report_date', REPORT_DATE), ('brand', BRAND), ('period', PERIOD), ('scope', SCOPE),
    ('total', OrderedDict([
        ('s0', TOTAL['s0']), ('s1', TOTAL['s1']), ('s2', TOTAL['s2']),
        ('s3', TOTAL['s3']), ('s4', TOTAL['s4']),
        ('r1', TOTAL_R[0]), ('r2', TOTAL_R[1]), ('r3', TOTAL_R[2]),
        ('r4', TOTAL_R[3]), ('rcum', TOTAL_R[4])])),
    ('benchmark', OrderedDict([
        ('bench_rate', list(BENCH_RATE)), ('bench_cum', BENCH_CUM),
        ('achieve', ACHIEVE), ('achieve_cum', ACHIEVE_CUM),
        ('stage_grade', STAGE_GRADE), ('breakpoint', 'S3→S4')])),
    ('stage_drops', OrderedDict([
        ('s0_s1', STAGE_DROPS[0]), ('s1_s2', STAGE_DROPS[1]),
        ('s2_s3', STAGE_DROPS[2]), ('s3_s4', STAGE_DROPS[3]),
        ('link_drop', LINK_DROP), ('non_interaction', NON_INTERACTION),
        ('field_drop_sum', FIELD_DROP_SUM)])),
    ('devices', OrderedDict((dk, OrderedDict([
        ('s0', DEV_AGG[dk]['s0']), ('s4', DEV_AGG[dk]['s4']),
        ('r3', funnel_rates(DEV_AGG[dk])[2]), ('r4', funnel_rates(DEV_AGG[dk])[3]),
        ('rcum', funnel_rates(DEV_AGG[dk])[4])])) for dk, *_ in DEVICES)),
    ('networks', OrderedDict((nk, OrderedDict([
        ('s0', NET_AGG[nk]['s0']), ('s4', NET_AGG[nk]['s4']),
        ('r4', funnel_rates(NET_AGG[nk])[3]),
        ('rcum', funnel_rates(NET_AGG[nk])[4])])) for nk, *_ in NETWORKS)),
    ('fields', OrderedDict((f['fid'], OrderedDict([
        ('name', f['name']), ('touch', f['touch']), ('dwell_p50', f['dwell']),
        ('modify_pct', f['modify_pct']), ('drop_pct', f['drop_pct']),
        ('drop', f['drop']), ('grade', f['grade'])])) for f in FIELD_ROWS)),
    ('clusters', OrderedDict((c['cid'], OrderedDict([
        ('name', c['name']), ('n', c['n']), ('pct', c['pct']), ('tend', c['tend'])]))
        for c in CLUSTER_ROWS)),
    ('replay', OrderedDict([('n', REPLAY_N), ('coverage_pct', REPLAY_COVERAGE)])),
    ('pay_fail', OrderedDict([('total', PAY_FAIL)] + [(n, fail_alloc[n]) for n, _ in PAY_FAIL_REASONS])),
    ('obstacles', OrderedDict((o['oid'], OrderedDict([
        ('name', o['name']), ('grade', o['grade']), ('affected', o['affected']),
        ('coef', o['coef']), ('rescue', o['rescue']), ('priority', o['priority'])]))
        for o in OBSTACLES)),
    ('rescue', OrderedDict([('total_orders', RESCUE_TOTAL), ('aov', AOV),
                            ('gmv', RESCUE_GMV)])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
print('total:', stats['total'])
print('achieve:', ACHIEVE, 'cum:', ACHIEVE_CUM)
print('link_drop:', LINK_DROP, 'field:', FIELD_DROP_SUM, 'non_int:', NON_INTERACTION)
print('obstacles:', [(o['oid'], o['grade'], o['rescue'], o['priority']) for o in OBSTACLES])
print('rescue:', RESCUE_TOTAL, 'gmv:', RESCUE_GMV)
print('weak_r4:', weak_r4, 'wifi:', wifi_r4, '4g:', g4_r4, 'mini_r3/r4:', mini_r3, mini_r4)
print('coverage:', REPLAY_COVERAGE)
