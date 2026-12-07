#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037473921830719 配置会员升级条件（P1 meta_hit=true）
# 场景：棉朵BloomBaby双11大促期会员升级规则——活动订单计入口径+防刷规则+降级保护期。
# 与T1（常规年度路径）刻意差异化：本题只做活动期特殊规则口径，不重做多维门槛设计。
# 全部关键数字由本脚本重算并断言：订单计入/剔除、冲刺成长值、迁移矩阵、保护期豁免、成本三口径。

import json
import os
import random
import sys
from collections import OrderedDict, defaultdict
from datetime import date, timedelta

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

TID = '7709037473921830719'
N_MEM = 60
TIERS = ['普通', '银卡', '金卡', '黑卡']
TIDX = {t: i for i, t in enumerate(TIERS)}

# ---------- 常规规则（附件01，2025年度，沿用至2026-01-01常规评估） ----------
REG_THR = OrderedDict([('银卡', 3000), ('金卡', 8000), ('黑卡', 20000)])
BENEFIT_COST = OrderedDict([('普通', 0.5), ('银卡', 3.0), ('金卡', 8.0), ('黑卡', 18.0)])

# ---------- 双11窗口与评估时点 ----------
P0, P1 = date(2025, 11, 8), date(2025, 11, 21)
PROMO_DAYS = (P1 - P0).days + 1                      # 14
EVAL = date(2025, 11, 22)                            # 冲刺评估日
FREEZE_END = date(2025, 12, 21)                      # 降级保护期止（11-22~12-21=30天）
FREEZE_DAYS = (FREEZE_END - EVAL).days + 1           # 30
UP_FROZEN_END = EVAL + timedelta(days=90)            # 升级冻结止 2026-02-20
REG_EVAL = date(2026, 1, 1)                           # 常规年度评估日

# ---------- 双11活动成长值系数（附件04 UP-03） ----------
ACT_SPEND, ACT_ORD, ACT_DAY = 5, 15, 4                # 实付×5 + 订单×15 + 活跃天数×4

# ---------- 防刷阈值（附件03） ----------
RS01_ADDR_MIN = 4        # 同一会员同一收货地址有效订单≥4笔 → 该地址订单不计
RS02_ACCT_MIN = 3        # 同一支付账户关联≥3个会员 → 该账户订单不计+风控复核
RS03_DAY_MIN = 3         # 会员任一自然日有效订单≥3笔 → 会员双11成长值全不计
RS04_BUNDLE_MAX = 20.0   # 跨店凑单标记且实付<$20 → 不计
RS05_REFUND_RATIO = 0.5  # 会员双11退款/实付>50% → 会员双11成长值全不计
EXEMPT_PCT = 0.90        # 达标豁免线=当前等级门槛×90%
EXEMPT_MIN_ORD = 3       # 豁免另需双11计入订单≥3笔
BLACK_PROTECT_DAYS = 365 # 黑卡保底12个月

CH_WEIGHTS = [('Shopify独立站', .30), ('小程序', .20), ('天猫国际', .15),
              ('Amazon US', .10), ('TikTok Shop', .10), ('线下门店', .15)]
CHS = [c for c, _ in CH_WEIGHTS]
CH_P = [w for _, w in CH_WEIGHTS]
OTYPES = ['现货全款', '预售全款', '预售定金待尾款', '预售定金尾款已付']

random.seed(20251122)


def level(g):
    if g >= REG_THR['黑卡']:
        return '黑卡'
    if g >= REG_THR['金卡']:
        return '金卡'
    if g >= REG_THR['银卡']:
        return '银卡'
    return '普通'


# ================= 会员与订单生成 =================
members = []
orders = []
_oid = [0]


def new_member(mid, ch, reg, cur, gv24, gvreg, adays, black_since=None):
    m = dict(id=mid, ch=ch, reg=reg, cur=cur, gv24=gv24, gvreg=gvreg,
             adays=adays, black_since=black_since, orders=[])
    members.append(m)
    return m


def add_order(m, d, otype, paid, refund=0.0, acct=None, addr=None, qty=1,
              bundle=False, status='已完成', deposit=0.0, balance=0.0,
              list_price=None):
    _oid[0] += 1
    o = dict(oid='O-%04d' % _oid[0], mid=m['id'],
             date=d.isoformat() if isinstance(d, date) else d,
             otype=otype, list_price=round(list_price if list_price is not None else paid * 1.1, 2),
             deposit=round(deposit, 2), balance=round(balance, 2),
             paid=round(paid, 2), refund=round(refund, 2),
             acct=acct or ('PAY-' + m['id']),
             addr=addr or ('ADR-%s-%d' % (m['id'], len(m['orders']) + 1)),
             qty=qty, bundle=bundle, status=status)
    m['orders'].append(o)
    orders.append(o)
    return o


def D(mmdd):
    return date(2025, 11, int(mmdd))


# ---------- 边界案例会员 M-0001~M-0015（确定性设计） ----------
# --- 升级案例 ---
m = new_member('M-0001', 'Shopify独立站', '2024-03-11', '普通', 2600, 2750, 10)
add_order(m, D(9), '现货全款', 30.00); add_order(m, D(12), '现货全款', 40.00)
add_order(m, D(15), '预售全款', 50.00)                       # 冲刺3435→银卡

m = new_member('M-0002', '小程序', '2023-08-02', '银卡', 7300, 7700, 12)
add_order(m, D(8), '现货全款', 12.00); add_order(m, D(10), '现货全款', 18.00)
add_order(m, D(13), '预售定金尾款已付', 30.00, deposit=15.00, balance=15.00)  # 只计尾款15
add_order(m, D(16), '现货全款', 5.00)                        # 冲刺8058→金卡贴线

m = new_member('M-0003', '天猫国际', '2025-01-19', '普通', 2500, 2720, 8)
add_order(m, D(9), '现货全款', 20.00); add_order(m, D(14), '现货全款', 10.00)
                                                                     # 冲刺2932<3000贴线未达
m = new_member('M-0004', 'Amazon US', '2023-11-27', '银卡', 6100, 5600, 6)
add_order(m, D(10), '现货全款', 60.00); add_order(m, D(15), '预售全款', 40.00)
                                                                     # 冲刺6154→银卡不变
m = new_member('M-0005', '线下门店', '2022-06-30', '金卡', 15000, 19400, 14)
add_order(m, D(8), '现货全款', 30.00); add_order(m, D(10), '预售全款', 40.00)
add_order(m, D(12), '现货全款', 25.00)
add_order(m, D(15), '预售定金尾款已付', 30.00, deposit=10.00, balance=20.00)
add_order(m, D(18), '现货全款', 15.00)                       # 冲刺20181→黑卡

# --- 降级候选/保护期案例 ---
m = new_member('M-0006', 'TikTok Shop', '2024-05-08', '金卡', 8500, 7300, 5)
add_order(m, D(9), '现货全款', 25.00); add_order(m, D(11), '现货全款', 20.00)
add_order(m, D(13), '预售全款', 15.00)                       # 冲刺7665→候选，豁免(≥7200且3单)
m = new_member('M-0007', '小程序', '2023-02-14', '金卡', 8200, 7000, 3)
add_order(m, D(10), '现货全款', 12.00); add_order(m, D(15), '现货全款', 8.00)
                                                                     # 冲刺7142<7200→待降级
m = new_member('M-0008', 'Shopify独立站', '2024-09-25', '银卡', 3400, 2620, 2)
add_order(m, D(12), '现货全款', 10.00)                       # 冲刺2693<2700→待降级(银→普)
m = new_member('M-0009', '天猫国际', '2021-12-01', '黑卡', 26000, 18200, 4, black_since='2025-06-15')
add_order(m, D(9), '现货全款', 25.00); add_order(m, D(14), '预售全款', 15.00)
                                                                     # 冲刺18446→候选，黑卡保底
m = new_member('M-0010', '线下门店', '2023-07-19', '银卡', 3600, 2710, 4)
add_order(m, D(8), '现货全款', 12.00); add_order(m, D(11), '现货全款', 10.00)
add_order(m, D(15), '现货全款', 8.00)                        # 冲刺2921→候选，豁免(≥2700且3单)

# --- 防刷案例 ---
m = new_member('M-0011', '小程序', '2024-04-06', '银卡', 7000, 7200, 12)
for p in (50.00, 60.00, 70.00, 30.00):                        # 4单同日11-13→RS-03会员级清零
    add_order(m, D(13), '现货全款' if p != 70.00 else '预售全款', p)
m = new_member('M-0012', 'Shopify独立站', '2025-02-11', '普通', 2700, 2800, 6)
add_order(m, D(9), '现货全款', 100.00, refund=100.00, status='已退货')
add_order(m, D(10), '现货全款', 80.00, refund=80.00, status='已退货')
add_order(m, D(11), '预售全款', 60.00, refund=60.00, status='已退货')
add_order(m, D(13), '现货全款', 20.00)
add_order(m, D(16), '现货全款', 60.00)                       # 退款240/实付320=75%→RS-05清零
m = new_member('M-0013', '天猫国际', '2024-10-03', '普通', 1800, 2000, 7)
for i, (dd, p) in enumerate([(9, 40), (10, 50), (11, 60), (12, 70)]):
    add_order(m, D(dd), '现货全款', float(p), addr='ADR-M0013-1')   # 同址4笔→RS-01剔除
add_order(m, D(15), '现货全款', 30.00, addr='ADR-M0013-2')          # 异址1笔计入
m = new_member('M-0014', 'Amazon US', '2023-05-21', '普通', 1700, 1800, 5)
add_order(m, D(9), '现货全款', 45.00, acct='PAY-POOL-07', addr='ADR-M0014-1')
add_order(m, D(13), '预售全款', 55.00, acct='PAY-POOL-07', addr='ADR-M0014-2')
add_order(m, D(16), '现货全款', 20.00, acct='PAY-M0014', addr='ADR-M0014-3')  # 自有账户计入
m = new_member('M-0015', 'TikTok Shop', '2024-06-17', '普通', 2400, 2550, 9)
add_order(m, D(9), '现货全款', 15.00, bundle=True)          # 凑单且<20→RS-04剔除
add_order(m, D(12), '现货全款', 25.00, bundle=True)         # 凑单但≥20→计入
add_order(m, D(15), '现货全款', 12.00)                      # 非凑单小额→计入
add_order(m, D(18), '现货全款', 30.00)                      # 冲刺2966<3000（若$15计入则3041升级→RS-04阻断）

EDGE_IDS = {'M-0001','M-0002','M-0003','M-0004','M-0005','M-0006','M-0007',
            'M-0008','M-0009','M-0010','M-0011','M-0012','M-0013','M-0014','M-0015'}
POOL_EXTRA = ['M-0041', 'M-0042']   # 与M-0014共用PAY-POOL-07的随机会员


# ---------- 随机会员 M-0016~M-0060 ----------
ARCH = [  # (权重, gvreg区间, cur等级, gv24区间, black_since策略)
    ('P稳态', 0.24, (500, 2700), '普通', (400, 2900), None),
    ('银稳态', 0.24, (3400, 7800), '银卡', (3100, 7900), None),
    ('金稳态', 0.16, (8200, 18000), '金卡', (8100, 19500), None),
    ('黑稳态', 0.07, (21000, 30000), '黑卡', (21000, 45000), 'recent'),
    ('金降银', 0.13, (6200, 7400), '金卡', (8100, 9800), None),
    ('银降普', 0.13, (2500, 2980), '银卡', (3100, 4200), None),
    ('黑降', 0.03, (17500, 19900), '黑卡', (20500, 30000), 'expired'),
]
AW = [a[1] for a in ARCH]


def pick_arch():
    r = random.random() * sum(AW)
    acc = 0
    for a in ARCH:
        acc += a[1]
        if r <= acc:
            return a
    return ARCH[0]


def rand_date():
    return P0 + timedelta(days=random.randint(0, PROMO_DAYS - 1))


def gen_random_orders(m):
    n = random.choice([1, 2, 2, 3, 3, 4, 4, 5])
    used = defaultdict(int)
    for _ in range(n):
        d = None
        for _try in range(30):
            cand = rand_date()
            if used[cand] < 2:
                d = cand
                break
        if d is None:
            d = rand_date()
        used[d] += 1
        r = random.random()
        if r < 0.52:
            otype, paid, status, refund, dep, bal = '现货全款', round(random.uniform(18, 280), 2), '已完成', 0.0, 0.0, 0.0
        elif r < 0.68:
            otype, paid, status, refund, dep, bal = '预售全款', round(random.uniform(50, 420), 2), '已完成', 0.0, 0.0, 0.0
        elif r < 0.82:
            dep = round(random.uniform(15, 90), 2)
            otype, paid, status, refund, bal = '预售定金待尾款', dep, '待付尾款', 0.0, round(random.uniform(60, 320), 2)
        else:
            dep = round(random.uniform(15, 80), 2)
            bal = round(random.uniform(50, 300), 2)
            otype, paid, status, refund = '预售定金尾款已付', round(dep + bal, 2), '已完成', 0.0
        if status == '已完成' and otype != '预售定金待尾款':
            rr = random.random()
            if rr < 0.02:
                status, refund = '已退货', paid
            elif rr < 0.06:
                status = '部分退货'
                refund = round(paid * random.uniform(0.1, 0.5), 2)
        elif status == '待付尾款' and random.random() < 0.04:
            status, paid, refund, dep, bal = '已取消', 0.0, 0.0, 0.0, 0.0
        bundle = bool(paid and paid < 30 and random.random() < 0.12)
        add_order(m, d, otype, paid, refund=refund, bundle=bundle,
                  qty=random.randint(1, 4), status=status, deposit=dep, balance=bal)


for i in range(16, 61):
    mid = 'M-%04d' % i
    arch = pick_arch()
    _, w, gvreg_rng, cur, gv24_rng, bs = arch
    gvreg = random.randint(*gvreg_rng)
    gv24 = random.randint(*gv24_rng)
    adays = random.randint(2, 14)
    if bs == 'recent':
        black_since = '2025-%02d-%02d' % (random.randint(2, 10), random.randint(1, 28))
    elif bs == 'expired':
        black_since = '2024-%02d-%02d' % (random.randint(10, 12), random.randint(1, 28))
    else:
        black_since = None
    reg = '%d-%02d-%02d' % (random.randint(2021, 2025), random.randint(1, 12), random.randint(1, 28))
    m = new_member(mid, random.choices(CHS, CH_P)[0], reg, cur, gv24, gvreg, adays, black_since)
    gen_random_orders(m)

# 共用支付账户 PAY-POOL-07：M-0014 + 两名随机会员全部订单改挂该账户
for m in members:
    if m['id'] in POOL_EXTRA:
        for o in m['orders']:
            o['acct'] = 'PAY-POOL-07'

# ================= 防刷识别（附件03 RS-01~05） =================
# RS-03 单日高频：会员任一自然日有效订单(非已取消)≥3笔 → 会员双11成长值全不计
_day_cnt = defaultdict(lambda: defaultdict(int))
for o in orders:
    if o['status'] != '已取消':
        _day_cnt[o['mid']][o['date']] += 1
rs03_members = {mid for mid, dd in _day_cnt.items()
                for d, c in dd.items() if c >= RS03_DAY_MIN}

# RS-05 退货率异常：会员双11退款合计/实付合计>50% → 会员双11成长值全不计
_paid = defaultdict(float)
_ref = defaultdict(float)
for o in orders:
    if o['status'] != '已取消':
        _paid[o['mid']] += o['paid']
        _ref[o['mid']] += o['refund']
rs05_members = {mid for mid in _paid
                if _paid[mid] > 0 and _ref[mid] / _paid[mid] > RS05_REFUND_RATIO}

# RS-02 支付账户关联：同一支付账户关联≥3个会员 → 该账户订单不计+风控复核
_acct_ms = defaultdict(set)
for o in orders:
    if o['status'] != '已取消':
        _acct_ms[o['acct']].add(o['mid'])
rs02_accts = {a for a, ms in _acct_ms.items() if len(ms) >= RS02_ACCT_MIN}
rs02_members = set().union(*(_acct_ms[a] for a in rs02_accts)) if rs02_accts else set()

# RS-01 同地址聚集：同一会员同一收货地址有效订单≥4笔 → 该地址订单不计
_addr_cnt = defaultdict(int)
for o in orders:
    if o['status'] != '已取消':
        _addr_cnt[(o['mid'], o['addr'])] += 1
rs01_keys = {k for k, c in _addr_cnt.items() if c >= RS01_ADDR_MIN}


def member_fraud(mid):
    return mid in rs03_members or mid in rs05_members


def eval_order(o):
    """返回(计入金额,计入笔数,判定原因)。金额/笔数为0表示不计入。"""
    if o['status'] == '已取消':
        return 0.0, 0, '已取消订单不计'
    if o['mid'] in rs03_members:
        return 0.0, 0, 'RS-03单日高频·会员级清零'
    if o['mid'] in rs05_members:
        return 0.0, 0, 'RS-05退货率异常·会员级清零'
    if o['acct'] in rs02_accts:
        return 0.0, 0, 'RS-02支付账户关联'
    if (o['mid'], o['addr']) in rs01_keys:
        return 0.0, 0, 'RS-01同地址聚集'
    if o['bundle'] and o['paid'] < RS04_BUNDLE_MAX:
        return 0.0, 0, 'RS-04凑单小额(<$%d)' % RS04_BUNDLE_MAX
    if o['otype'] == '预售定金待尾款':
        return 0.0, 0, 'UP-02定金时点不计(待尾款)'
    base = o['paid'] if o['otype'] in ('现货全款', '预售全款') else o['balance']
    amt = round(max(base - o['refund'], 0.0), 2)
    if amt <= 0:
        return 0.0, 0, 'UP-02退货净额为0'
    return amt, 1, '计入'


def count_base_desc(o):
    if o['otype'] in ('现货全款', '预售全款'):
        return '实付合计'
    if o['otype'] == '预售定金尾款已付':
        return '尾款金额'
    return '—'


# ================= 双11冲刺评估 =================
for m in members:
    sp = od = 0.0
    oc = 0
    for o in m['orders']:
        amt, cnt, reason = eval_order(o)
        o['counted_amt'] = amt
        o['counted_ord'] = cnt
        o['reason'] = reason
        o['count_base'] = count_base_desc(o)
        sp += amt
        oc += cnt
    m['spend_c'] = round(sp, 2)
    m['ord_c'] = oc
    if member_fraud(m['id']):
        m['act_gv'] = 0.0
        m['fraud'] = '会员级'
    else:
        m['act_gv'] = round(m['spend_c'] * ACT_SPEND + m['ord_c'] * ACT_ORD
                           + m['adays'] * ACT_DAY, 2)
        m['fraud'] = '—'
    m['gv_promo'] = round(m['gvreg'] + m['act_gv'], 2)
    m['target'] = level(m['gv_promo'])

    c, t = m['cur'], m['target']
    if TIDX[t] > TIDX[c]:
        m['move'] = '升级'
        m['protect'] = '—'
        m['prot_level'] = t          # 保护期内即新等级
        m['steady'] = t
    elif TIDX[t] == TIDX[c]:
        m['move'] = '不变'
        m['protect'] = '—'
        m['prot_level'] = c
        m['steady'] = c
    else:
        m['move'] = '降级候选'
        m['prot_level'] = c          # 冻结期内不降级，仍按原等级
        if c == '黑卡' and m['black_since'] and \
                (EVAL - date.fromisoformat(m['black_since'])).days < BLACK_PROTECT_DAYS:
            m['protect'] = '黑卡保底'
        elif m['gv_promo'] >= REG_THR[c] * EXEMPT_PCT and m['ord_c'] >= EXEMPT_MIN_ORD:
            m['protect'] = '达标豁免'
        else:
            m['protect'] = '待降级'
        if m['protect'] == '黑卡保底':
            black_until = date.fromisoformat(m['black_since']) + timedelta(days=BLACK_PROTECT_DAYS)
            m['steady'] = c if black_until > REG_EVAL else t
        else:
            m['steady'] = t           # 2026-01-01常规评估按同口径快照判定→应达等级

# ================= 汇总 =================
def dist(key):
    d = OrderedDict((t, 0) for t in TIERS)
    for m in members:
        d[m[key]] += 1
    return d


cur_dist = dist('cur')
tgt_dist = dist('target')
std_dist = dist('steady')
prot_dist = dist('prot_level')

move_cnt = defaultdict(int)
prot_cnt = defaultdict(int)
for m in members:
    move_cnt[m['move']] += 1
    if m['move'] == '降级候选':
        prot_cnt[m['protect']] += 1

# 迁移矩阵（行=现行，列=冲刺应达）
MIG = OrderedDict(((o, n), 0) for o in TIERS for n in TIERS)
for m in members:
    MIG[(m['cur'], m['target'])] += 1

cost_cur = round(sum(BENEFIT_COST[m['cur']] for m in members), 2)
cost_prot = round(sum(BENEFIT_COST[m['prot_level']] for m in members), 2)
cost_std = round(sum(BENEFIT_COST[m['steady']] for m in members), 2)

# 防刷命中统计
n_ord_total = len(orders)
n_ord_cancel = sum(1 for o in orders if o['status'] == '已取消')
n_ord_counted = sum(o['counted_ord'] for o in orders)
n_ord_excluded = n_ord_total - n_ord_cancel - n_ord_counted
sum_paid = round(sum(o['paid'] for o in orders), 2)
sum_counted = round(sum(o['counted_amt'] for o in orders), 2)
sum_refund = round(sum(o['refund'] for o in orders if o['status'] != '已取消'), 2)

reason_cnt = defaultdict(int)
for o in orders:
    reason_cnt[o['reason']] += 1

up_members = [m for m in members if m['move'] == '升级']
down_cand = [m for m in members if m['move'] == '降级候选']
exempt_members = [m for m in down_cand if m['protect'] == '达标豁免']
pending_members = [m for m in down_cand if m['protect'] == '待降级']
black_prot = [m for m in down_cand if m['protect'] == '黑卡保底']

# 贴线案例：冲刺GV距任一门槛±3%
near = []
for m in members:
    for t, thr in REG_THR.items():
        if thr and abs(m['gv_promo'] - thr) / thr <= 0.03:
            near.append((m['id'], m['gv_promo'], t, thr))

print('=== 汇总 ===')
print('会员%d 订单%d(取消%d 计入%d 剔除%d) 实付合计$%.2f 计入$%.2f 退款$%.2f'
      % (len(members), n_ord_total, n_ord_cancel, n_ord_counted, n_ord_excluded,
         sum_paid, sum_counted, sum_refund))
print('现行分布', dict(cur_dist))
print('冲刺应达', dict(tgt_dist))
print('稳态等级 ', dict(std_dist))
print('迁移: 升级%d 不变%d 降级候选%d(豁免%d 保底%d 待降级%d)'
      % (move_cnt['升级'], move_cnt['不变'], move_cnt['降级候选'],
         prot_cnt['达标豁免'], prot_cnt['黑卡保底'], prot_cnt['待降级']))
print('成本: 现行$%.1f/月 保护期$%.1f/月 稳态$%.1f/月' % (cost_cur, cost_prot, cost_std))
print('RS03:', sorted(rs03_members), 'RS05:', sorted(rs05_members))
print('RS02账户:', sorted(rs02_accts), '关联会员:', sorted(rs02_members))
print('RS01地址键:', sorted(rs01_keys))
print('贴线:', near)
for m in members:
    if m['move'] != '不变' or m['fraud'] != '—':
        print('  %s cur=%s gvreg=%.0f act=%.0f gv=%.0f tgt=%s move=%s prot=%s ord_c=%d spend_c=%.2f fraud=%s'
              % (m['id'], m['cur'], m['gvreg'], m['act_gv'], m['gv_promo'], m['target'],
                 m['move'], m['protect'], m['ord_c'], m['spend_c'], m['fraud']))


# ================= 校验 =================
def validate():
    # 结构不变量
    assert len(members) == N_MEM == 60
    assert all(P0.isoformat() <= o['date'] <= P1.isoformat() for o in orders)
    assert sum(cur_dist.values()) == sum(tgt_dist.values()) == sum(std_dist.values()) == 60
    # 矩阵行列合计
    for t in TIERS:
        assert sum(MIG[(t, n)] for n in TIERS) == cur_dist[t]
        assert sum(MIG[(o, t)] for o in TIERS) == tgt_dist[t]
    # 迁移计数
    assert move_cnt['升级'] + move_cnt['不变'] + move_cnt['降级候选'] == 60
    assert sum(prot_cnt.values()) == move_cnt['降级候选']
    # 成本勾稽
    assert abs(cost_cur - sum(BENEFIT_COST[m['cur']] for m in members)) < 1e-6
    assert abs(cost_prot - sum(BENEFIT_COST[m['prot_level']] for m in members)) < 1e-6
    assert abs(cost_std - sum(BENEFIT_COST[m['steady']] for m in members)) < 1e-6
    # 窗口与日期
    assert PROMO_DAYS == 14
    assert FREEZE_DAYS == 30 and FREEZE_END == date(2025, 12, 21)
    assert UP_FROZEN_END == date(2026, 2, 20)
    # 订单计数勾稽
    assert n_ord_counted + n_ord_excluded + n_ord_cancel == n_ord_total
    assert abs(sum_counted - sum(o['counted_amt'] for o in orders)) < 0.01
    # 设计案例落位
    by_id = {m['id']: m for m in members}
    assert by_id['M-0001']['move'] == '升级' and by_id['M-0001']['target'] == '银卡'
    assert by_id['M-0002']['move'] == '升级' and by_id['M-0002']['target'] == '金卡'
    assert by_id['M-0005']['move'] == '升级' and by_id['M-0005']['target'] == '黑卡'
    assert by_id['M-0003']['move'] == '不变' and by_id['M-0003']['target'] == '普通'
    assert by_id['M-0006']['protect'] == '达标豁免'
    assert by_id['M-0007']['protect'] == '待降级' and by_id['M-0007']['target'] == '银卡'
    assert by_id['M-0008']['protect'] == '待降级' and by_id['M-0008']['target'] == '普通'
    assert by_id['M-0009']['protect'] == '黑卡保底'
    assert by_id['M-0010']['protect'] == '达标豁免'
    assert by_id['M-0011']['act_gv'] == 0 and 'M-0011' in rs03_members
    assert by_id['M-0012']['act_gv'] == 0 and 'M-0012' in rs05_members
    assert by_id['M-0013']['ord_c'] == 1 and by_id['M-0013']['spend_c'] == 30.0
    assert by_id['M-0014']['ord_c'] == 1 and by_id['M-0014']['spend_c'] == 20.0
    assert by_id['M-0015']['ord_c'] == 3 and by_id['M-0015']['spend_c'] == 67.0
    assert by_id['M-0015']['move'] == '不变'
    assert 'PAY-POOL-07' in rs02_accts and len(rs02_members) == 3
    # 每个会员活动成长值公式复核
    for m in members:
        if m['fraud'] == '会员级':
            assert m['act_gv'] == 0
        else:
            exp = round(m['spend_c'] * ACT_SPEND + m['ord_c'] * ACT_ORD + m['adays'] * ACT_DAY, 2)
            assert abs(m['act_gv'] - exp) < 0.01
        assert abs(m['gv_promo'] - (m['gvreg'] + m['act_gv'])) < 0.01
        assert m['target'] == level(m['gv_promo'])
    print('validate OK: 升级%d 不变%d 候选%d(豁免%d 保底%d 待降%d) 成本%.1f/%.1f/%.1f'
          % (move_cnt['升级'], move_cnt['不变'], move_cnt['降级候选'],
             prot_cnt['达标豁免'], prot_cnt['黑卡保底'], prot_cnt['待降级'],
             cost_cur, cost_prot, cost_std))


# ================= 附件01 现行会员等级体系与升级条件 =================
def build_attachment1():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '等级体系'
    rows = [
        ['普通', '成长值<3,000', '$0.50', '会员价9折、生日券、积分1倍', '默认等级'],
        ['银卡', '成长值≥3,000', '$3.00', '会员价8折、等级月度积分100分、优先客服', '入门付费等级'],
        ['金卡', '成长值≥8,000', '$8.00', '会员价7.5折、等级月度积分300分、免邮券月2张', '中高价值等级'],
        ['黑卡', '成长值≥20,000', '$18.00', '会员价7折、等级月度积分500分、专属客服/新品优先', '最高等级'],
    ]
    write_table(ws, '棉朵BloomBaby · 附件01 现行会员等级体系与升级条件（2025年度，基准日2025-11-22）',
                ['等级', '成长值门槛', '月度权益成本(USD/会员/月)', '核心权益', '说明'],
                rows, [8, 18, 24, 52, 18])
    ws = wb.create_sheet('常规成长值规则')
    rules = [
        ['GV-01', '消费成长值', '近12月订单实付金额(USD)×10成长值/美元', '实付=订单成交金额(已扣促销)；退货按净额冲减', '主成长值来源'],
        ['GV-02', '订单成长值', '近12月订单笔数×20成长值/笔', '按订单创建计；同一订单多SKU合并计1笔', '鼓励购买频次'],
        ['GV-03', '活跃成长值', '近12月登录≥10天的月份数×50成长值/月', '按自然月判定，当月登录天数以埋点快照为准', '防刷：仅计达标月'],
        ['GV-04', '成长值有效期', '成长值按近12个月滚动计算；评估基准日取上年12月31日数据快照', '常规评估日=每年1月1日', '年度评估日执行'],
        ['GV-05', '等级门槛', '成长值≥3,000→银卡；≥8,000→金卡；≥20,000→黑卡；低于3,000→普通', '门槛按成长值绝对值', '—'],
        ['GV-06', '降级规则', '每年1月1日按上年12月成长值统一评估；低于当前等级门槛降一级；黑卡会员保底12个月不降级', '降级一次降一档；连续两年不达标降至普通', '—'],
        ['GV-07', '成长值查询口径', '会员成长值=GV-01+GV-02+GV-03合计；查询以会员中心"成长值"页为准', '三类成长值可在会员详情分别查看', '—'],
    ]
    write_table(ws, '棉朵BloomBaby · 附件01 常规成长值规则（GV-01~07，2025年度口径）',
                ['规则编号', '规则项', '规则内容', '阈值/口径', '备注'],
                rules, [10, 14, 64, 44, 20])
    save_wb(wb, os.path.join(ATT, '附件01_现行会员等级体系与升级条件.xlsx'))


# ================= 附件02 双11订单流水 =================
def build_attachment2():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '订单流水'
    hdr = ['订单号', '会员ID', '下单日期', '订单类型', '商品金额(USD)', '定金金额', '尾款金额',
           '实付合计', '退款金额', '支付账户ID', '收货地址ID', 'SKU件数', '是否跨店凑单', '订单状态']
    rows = []
    for o in sorted(orders, key=lambda x: (x['date'], x['oid'])):
        rows.append([o['oid'], o['mid'], o['date'], o['otype'], o['list_price'],
                     o['deposit'], o['balance'], o['paid'], o['refund'],
                     o['acct'], o['addr'], o['qty'], '是' if o['bundle'] else '否', o['status']])
    write_table(ws, '棉朵BloomBaby · 附件02 双11订单流水（2025-11-08~11-21，%d笔）' % len(orders),
                hdr, rows, [10, 9, 11, 15, 13, 10, 10, 10, 10, 14, 14, 9, 12, 10])
    ws = wb.create_sheet('口径说明')
    notes = [
        ['订单类型', '现货全款=下单即付清；预售全款=预售期一次付清；预售定金待尾款=仅付定金、尾款未付(状态=待付尾款)；预售定金尾款已付=定金+尾款均已支付'],
        ['实付合计', '该订单实际支付金额(定金+尾款或全款)，未扣退款'],
        ['退款金额', '已完成退款金额；已退货=全额退货，部分退货=部分退款'],
        ['尾款金额', '预售订单尾款应付金额；预售定金待尾款订单的尾款尚未支付'],
        ['支付账户ID/收货地址ID', '脱敏标识；同一ID视为同一支付账户/同一收货地址，用于防刷关联判定'],
        ['是否跨店凑单', '是=为凑跨店满减/跨店优惠将订单拆分的小额订单，由风控预标记'],
        ['订单状态', '已完成/待付尾款/部分退货/已退货/已取消；已取消=未付款取消'],
        ['数据范围', '仅含双11活动期(2025-11-08~11-21)产生的订单；双11前常规订单见附件05常规成长值快照'],
    ]
    write_table(ws, '附件02 字段口径说明', ['字段', '口径'], notes, [18, 120])
    save_wb(wb, os.path.join(ATT, '附件02_双11订单流水.xlsx'))


# ================= 附件03 防刷与异常订单规则 =================
def build_attachment3():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '防刷规则'
    rules = [
        ['RS-01', '同地址聚集', '同一会员同一收货地址ID在双11期间有效订单≥4笔',
         '该地址下全部订单不计入成长值；会员其他地址订单不受影响', '订单级剔除'],
        ['RS-02', '支付账户关联', '同一支付账户ID关联≥3个不同会员',
         '该支付账户下全部订单不计入成长值；涉及会员进入风控复核名单', '订单级剔除+复核'],
        ['RS-03', '单日高频', '会员任一自然日有效订单≥3笔',
         '该会员双11期间成长值(订单类+活跃类)全部不计入', '会员级清零'],
        ['RS-04', '凑单小额', '跨店凑单标记=是 且 实付合计<$20',
         '该笔订单不计入成长值；凑单订单实付≥$20按实付正常计入', '订单级剔除'],
        ['RS-05', '退货率异常', '会员双11期间退款合计/实付合计>50%',
         '该会员双11期间成长值全部不计入(退货刷单嫌疑)', '会员级清零'],
        ['RS-06', '申诉与复核', '命中RS-01~05的会员可在2025-11-25前提交申诉',
         '风控复核通过后恢复计入；逾期未申诉视为确认剔除结果', '程序性规则'],
    ]
    write_table(ws, '棉朵BloomBaby · 附件03 双11防刷与异常订单规则（RS-01~06）',
                ['规则编号', '规则项', '判定阈值', '处理口径', '级别'], rules,
                [10, 14, 52, 66, 14])
    ws = wb.create_sheet('判定口径')
    notes = [
        ['有效订单', '订单状态≠已取消的订单；已取消订单不参与任何计数与防刷判定'],
        ['会员级清零', 'RS-03/RS-05命中后，该会员双11期间订单类成长值与活跃天数成长值均不计入'],
        ['订单级剔除', 'RS-01/RS-02/RS-04仅剔除命中订单；同一会员其他订单与活跃天数正常计入'],
        ['计入顺序', '先判会员级(RS-03/RS-05)→再判订单级(RS-02账户→RS-01地址→RS-04凑单)→最后按附件04 UP-02计入口径计金额'],
        ['复核名单', 'RS-02关联会员与RS-03/RS-05命中会员进入风控复核名单，复核结果于2025-11-25前反馈'],
    ]
    write_table(ws, '附件03 判定口径说明', ['口径项', '声明'], notes, [18, 120])
    save_wb(wb, os.path.join(ATT, '附件03_双11防刷与异常订单规则.xlsx'))


# ================= 附件04 双11升级口径方案 =================
def build_attachment4():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '口径参数'
    ups = [
        ['UP-01', '统计窗口', '双11冲刺窗口=2025-11-08~11-21(14天)；冲刺成长值=常规快照(截至2025-10-31滚动12月)+双11活动成长值',
         '2025-11-22冲刺评估', '活动期特殊口径，不沿用自然月滚动'],
        ['UP-02', '活动订单计入口径', '现货全款/预售全款按实付净额计；预售定金待尾款不计(定金时点)；预售定金尾款已付按尾款净额计(尾款时点)；已取消不计；退货按实付-退款净额，全额退货不计订单数',
         '见附件02订单类型与状态', '全款/定金/尾款时点是核心差异点'],
        ['UP-03', '活动成长值系数', '活动成长值=计入实付×5 + 计入订单数×15 + 活跃天数×4',
         '系数低于常规(×10/×20/×50)，抑制大促刷量', '2025-11-22起执行'],
        ['UP-04', '防刷联动', '计入成长值前须先按附件03 RS-01~05剔除命中订单/会员',
         '剔除结果以风控复核为准', '2025-11-22起执行'],
        ['UP-05', '等级门槛', '冲刺评估沿用常规门槛：成长值≥3,000→银卡；≥8,000→金卡；≥20,000→黑卡',
         '与附件01 GV-05一致', '允许跨级升级'],
        ['UP-06', '升级生效与冻结', '2025-11-22达标会员即时升级，享90天等级冻结(至2026-02-20)，期内不降级',
         '冻结期内权益按新等级发放', '2025-11-22生效'],
        ['UP-07', '降级保护期', '2025-11-22~12-21为降级保护期(30天)：期内不执行任何降级；期满按2026-01-01常规评估执行',
         '达标豁免=冲刺成长值≥当前等级门槛×90% 且 双11计入订单≥3笔 → 豁免一次降级', '保护期30天'],
        ['UP-08', '评估边界', '冲刺评估只判定升级方向，不直接执行降级；降级候选进入保护期流程；黑卡保底12个月规则延续',
         '2026-01-01常规评估按届时成长值重新判定', '口径边界声明'],
    ]
    write_table(ws, '棉朵BloomBaby · 附件04 双11升级口径方案（UP-01~08，拟配置）',
                ['规则编号', '配置项', '口径内容', '生效/边界'], ups, [10, 16, 96, 30])
    ws = wb.create_sheet('计入口径明细')
    rows = [
        ['现货全款', '实付合计', '实付合计-退款金额(下限0)', '净额>0计1笔订单'],
        ['预售全款', '实付合计', '实付合计-退款金额(下限0)', '净额>0计1笔订单'],
        ['预售定金尾款已付', '尾款金额', '尾款金额-退款金额(下限0)', '净额>0计1笔订单；定金部分永不计入'],
        ['预售定金待尾款', '—', '0(定金时点不计)', '不计入金额与订单数；待尾款支付后按尾款另计'],
        ['已取消', '—', '0', '不参与任何判定'],
        ['退货订单', '净额口径', '计入金额=max(计入口径基数-退款金额,0)', '净额=0时订单数不计'],
    ]
    write_table(ws, 'UP-02 活动订单计入口径明细（按订单类型）',
                ['订单类型', '计入口径基数', '计入金额公式', '订单数判定'], rows, [18, 14, 44, 40])
    save_wb(wb, os.path.join(ATT, '附件04_双11升级口径方案.xlsx'))


# ================= 附件05 会员主数据与双11快照 =================
def build_attachment5():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '会员快照'
    hdr = ['会员ID', '注册渠道', '注册日期', '当前等级(2025-01-01评估)', '2024评估成长值',
           '近12月常规成长值(截至2025-10-31)', '双11活跃天数', '黑卡达成日', '双11订单数', '双11实付合计(USD)']
    rows = []
    for m in sorted(members, key=lambda x: x['id']):
        rows.append([m['id'], m['ch'], m['reg'], m['cur'], m['gv24'], m['gvreg'],
                     '%d天' % m['adays'], m['black_since'] or '—',
                     len(m['orders']), '%.2f' % sum(o['paid'] for o in m['orders'])])
    write_table(ws, '棉朵BloomBaby · 附件05 会员主数据与双11快照（%d名会员，基准日2025-11-22）' % len(members),
                hdr, rows, [10, 13, 12, 20, 13, 26, 11, 12, 11, 18])
    ws = wb.create_sheet('口径说明')
    notes = [
        ['当前等级', '2025-01-01年度评估结果，按2024年度成长值判定(常规门槛3000/8000/20000)'],
        ['2024评估成长值', '2025-01-01评估基数(2024年度成长值)，仅用于等级来源追溯'],
        ['近12月常规成长值', '截至2025-10-31滚动12个月(2024-11~2025-10)常规口径成长值=实付×10+订单×20+活跃达标月×50，为冲刺评估基数(UP-01)'],
        ['双11活跃天数', '2025-11-08~11-21期间单日有登录行为的天数(单日登录≥1次，埋点快照)，最大14天'],
        ['黑卡达成日', '仅黑卡会员填写；黑卡保底12个月自达成日起算(附件01 GV-06)'],
        ['双11订单数/实付合计', '附件02口径汇总，未做任何剔除；计入与否须按附件03/04规则判定'],
        ['冲刺成长值', '不在本表给出，须由解题方按 UP-01/02/03/04 自行计算=常规快照+活动成长值'],
    ]
    write_table(ws, '附件05 字段口径说明', ['字段', '口径'], notes, [20, 120])
    save_wb(wb, os.path.join(ATT, '附件05_会员主数据与双11快照.xlsx'))


# ================= deliverable 配置方案 =================
def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '规则配置对比'
    rows = [
        ['统计窗口', '近12月滚动(自然月)', '常规快照(截至10-31)+双11窗口(11-08~21)', '活动期特殊口径'],
        ['活动订单计入口径', '不区分订单类型', '全款按实付净额/定金待尾款不计/尾款已付按尾款/退货按净额/取消不计', 'UP-02'],
        ['活动成长值系数', '实付×10+订单×20+活跃月×50', '计入实付×5+计入订单×15+活跃天数×4', 'UP-03，系数下调抑制刷量'],
        ['防刷规则', '常规风控', 'RS-01~05订单级/会员级剔除+RS-06申诉复核', 'UP-04联动附件03'],
        ['等级门槛', '银3,000/金8,000/黑20,000', '同常规门槛', 'UP-05'],
        ['升级生效', '年度评估日(1-1)统一', '11-22达标即时升级+90天冻结(至2026-02-20)', 'UP-06'],
        ['降级规则', '1-1评估降级+黑卡保底12月', '冲刺评估不执行降级；11-22~12-21保护期30天冻结', 'UP-07/UP-08'],
        ['达标豁免', '无', '冲刺GV≥门槛×90%且计入订单≥3 → 豁免一次降级', 'UP-07'],
    ]
    write_table(ws, '棉朵BloomBaby · 《双11会员升级规则配置方案》Sheet1 规则配置对比（常规 vs 双11冲刺口径）',
                ['配置项', '常规年度口径', '双11冲刺口径', '规则编号'], rows, [16, 40, 60, 12])

    ws = wb.create_sheet('订单计入口径判定')
    hdr = ['订单号', '会员ID', '下单日期', '订单类型', '实付合计', '退款金额', '计入口径基数',
           '计入金额', '计入笔数', '判定原因']
    rows = []
    tot_in_amt = tot_in_ord = 0.0
    for o in sorted(orders, key=lambda x: (x['date'], x['oid'])):
        rows.append([o['oid'], o['mid'], o['date'], o['otype'], o['paid'], o['refund'],
                     o['count_base'], o['counted_amt'], o['counted_ord'], o['reason']])
        tot_in_amt += o['counted_amt']
        tot_in_ord += o['counted_ord']
    write_table(ws, 'Sheet2 活动订单计入口径判定（%d笔：计入%d笔/$%.2f，剔除%d笔）'
                % (len(orders), int(tot_in_ord), tot_in_amt, n_ord_excluded),
                hdr, rows, [10, 9, 11, 15, 10, 10, 12, 10, 9, 30])
    ws = wb.create_sheet('防刷识别结果')
    rows = [
        ['RS-01 同地址聚集', '≥4笔/地址', '%d个地址键' % len(rs01_keys),
         '、'.join('%s(%s)' % (k[0], k[1]) for k in sorted(rs01_keys)) or '—', '订单级剔除'],
        ['RS-02 支付账户关联', '≥3会员/账户', '%d个账户' % len(rs02_accts),
         '、'.join(sorted(rs02_accts)) + ' 涉及会员:' + '、'.join(sorted(rs02_members)), '订单级剔除+复核'],
        ['RS-03 单日高频', '≥3笔/日', '%d名会员' % len(rs03_members),
         '、'.join(sorted(rs03_members)) or '—', '会员级清零'],
        ['RS-04 凑单小额', '凑单标记且实付<$20', '%d笔' % reason_cnt['RS-04凑单小额(<$20)'],
         '见订单判定明细', '订单级剔除'],
        ['RS-05 退货率异常', '>50%', '%d名会员' % len(rs05_members),
         '、'.join(sorted(rs05_members)) or '—', '会员级清零'],
        ['RS-06 申诉复核', '11-25前申诉', '—', '命中会员可申诉，逾期视为确认', '程序性'],
    ]
    write_table(ws, 'Sheet3 防刷规则识别结果（RS-01~06）',
                ['规则', '阈值', '命中规模', '命中明细', '级别'], rows, [18, 16, 12, 80, 16])

    ws = wb.create_sheet('双11冲刺测算')
    hdr = ['会员ID', '注册渠道', '当前等级', '常规成长值(截至10-31)', '计入实付', '计入订单数',
           '活跃天数', '活动成长值', '冲刺成长值', '应达等级', '迁移方向', '保护标记']
    rows = []
    for m in sorted(members, key=lambda x: (-(TIDX[x['target']] - TIDX[x['cur']]), x['id'])):
        rows.append([m['id'], m['ch'], m['cur'], m['gvreg'], m['spend_c'], m['ord_c'],
                     '%d天' % m['adays'], m['act_gv'], m['gv_promo'], m['target'],
                     m['move'], m['protect']])
    write_table(ws, 'Sheet4 双11冲刺测算（60名会员：冲刺GV=常规快照+活动成长值）',
                hdr, rows, [10, 13, 9, 15, 10, 10, 9, 11, 12, 9, 10, 10])

    ws = wb.create_sheet('降级保护与成本影响')
    rows = [
        ['降级保护期', '2025-11-22~12-21（30天）', '期内不执行任何降级；期满按2026-01-01常规评估执行'],
        ['达标豁免', '冲刺GV≥门槛×90% 且 计入订单≥3', '豁免一次降级，冻结至2026-01-01评估'],
        ['黑卡保底', '黑卡达成起12个月内不降级', '保底期内候选直接豁免'],
        ['升级冻结', '2025-11-22起90天（至2026-02-20）', '升级会员期内不降级'],
        ['降级候选', '%d名' % len(down_cand), '其中豁免%d/黑卡保底%d/待降级%d'
         % (len(exempt_members), len(black_prot), len(pending_members))],
        ['月度权益成本(现行)', '$%.1f/月' % cost_cur, 'Σ当前等级×月度权益成本(0.5/3/8/18)'],
        ['月度权益成本(保护期内)', '$%.1f/月' % cost_prot, '升级者按新等级、降级候选按原等级'],
        ['月度权益成本(稳态)', '$%.1f/月' % cost_std, '2026-01-01后按应达等级（豁免/保底届满除外）'],
        ['成本差(稳态-现行)', '%+.1f USD/月' % (cost_std - cost_cur), '正=成本增加'],
    ]
    write_table(ws, 'Sheet5 降级保护期配置与权益成本影响',
                ['项目', '数值/口径', '说明'], rows, [22, 44, 80])
    # 候选名单明细
    start = ws.max_row + 2
    for c, h in enumerate(['降级候选会员', '当前等级', '冲刺成长值', '应达等级', '门槛×90%', '计入订单', '保护结果'], 1):
        ws.cell(row=start, column=c, value=h)
    style_header(ws, start, 7)
    r = start + 1
    for m in sorted(down_cand, key=lambda x: x['id']):
        vals = [m['id'], m['cur'], m['gv_promo'], m['target'],
                '%.0f' % (REG_THR[m['cur']] * EXEMPT_PCT), m['ord_c'], m['protect']]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    wrap_all(ws, min_row=start)

    ws = wb.create_sheet('口径说明与风险建议')
    rows = [
        ['净额口径', '退货订单按实付-退款净额计入；全额退货净额=0不计订单数；定金时点永不计入、尾款时点按尾款计'],
        ['会员级vs订单级', 'RS-03/RS-05为会员级清零(订单+活跃全不计)；RS-01/02/04为订单级剔除(其他订单与活跃天数仍计)'],
        ['豁免边界', '豁免线=当前等级门槛×90%(银2700/金7200/黑18000)；须同时满足计入订单≥3笔，两条件缺一不可'],
        ['冻结边界', '升级冻结90天至2026-02-20；降级保护30天至2025-12-21；保护期内降级候选仍按原等级计权益成本'],
        ['贴线提示', '冲刺GV距门槛±3%内会员建议评估日前复核：升级贴线怕流失、降级贴线怕误降'],
        ['风险建议1', 'RS-04凑单阈值$20偏低，建议大促后按实际拆单分布复核阈值并上调至$30'],
        ['风险建议2', 'PAY-POOL-07关联3会员建议冻结复核，确认是否为代付/家庭共用账户后再恢复计入'],
        ['风险建议3', '活动系数×5显著低于常规×10，需监控大促后会员活跃度是否持续走低'],
        ['风险建议4', '豁免会员2026-01-01将重新评估，建议12月中旬对豁免名单做二次触达提醒'],
        ['风险建议5', '双11后退货高峰期(11-22~12-05)退款可能继续冲减，建议1-1评估前跑一次退款净额复核'],
    ]
    write_table(ws, 'Sheet6 口径说明与风险建议', ['口径项/建议', '声明/内容'], rows, [18, 120])
    save_wb(wb, os.path.join(DEL, '双11会员升级规则配置方案.xlsx'))


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def write_table(ws, title, headers, rows, widths, header_row=2):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=c, value=h)
    style_header(ws, header_row, len(headers))
    for r, row in enumerate(rows, header_row + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=header_row)
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def write_stats():
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby双11大促期会员升级规则：活动订单计入口径+防刷规则+降级保护期',
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705057466896207670 ability文本6个条目，去除旧后缀[6/6]后pick全选合成[6/6]',
            'ability_pick': [0, 1, 2, 3, 4, 5],
        },
        'window': {
            'promo': '%s~%s(%d天)' % (P0.isoformat(), P1.isoformat(), PROMO_DAYS),
            'eval_date': EVAL.isoformat(),
            'downgrade_freeze': '%s~%s(%d天)' % (EVAL.isoformat(), FREEZE_END.isoformat(), FREEZE_DAYS),
            'upgrade_freeze_until': UP_FROZEN_END.isoformat(),
            'regular_eval': REG_EVAL.isoformat(),
        },
        'rules': {
            'regular_thresholds': dict(REG_THR),
            'activity_coef': {'spend': ACT_SPEND, 'ord': ACT_ORD, 'day': ACT_DAY},
            'fraud': {'RS01_addr_min': RS01_ADDR_MIN, 'RS02_acct_min': RS02_ACCT_MIN,
                      'RS03_day_min': RS03_DAY_MIN, 'RS04_bundle_max': RS04_BUNDLE_MAX,
                      'RS05_refund_ratio': RS05_REFUND_RATIO},
            'exempt': {'pct': EXEMPT_PCT, 'min_orders': EXEMPT_MIN_ORD},
            'benefit_cost': dict(BENEFIT_COST),
        },
        'orders': {
            'total': n_ord_total, 'cancelled': n_ord_cancel,
            'counted': int(n_ord_counted), 'excluded': n_ord_excluded,
            'paid_total': sum_paid, 'counted_total': sum_counted, 'refund_total': sum_refund,
            'by_reason': dict(reason_cnt),
        },
        'fraud': {
            'rs03_members': sorted(rs03_members), 'rs05_members': sorted(rs05_members),
            'rs02_accounts': sorted(rs02_accts), 'rs02_members': sorted(rs02_members),
            'rs01_keys': ['%s|%s' % k for k in sorted(rs01_keys)],
        },
        'migration': {
            'cur_dist': dict(cur_dist), 'target_dist': dict(tgt_dist), 'steady_dist': dict(std_dist),
            'prot_level_dist': dict(prot_dist),
            'move': dict(move_cnt), 'protect': dict(prot_cnt),
            'matrix': {'%s->%s' % k: v for k, v in MIG.items() if v},
            'upgrades': sorted(m['id'] for m in up_members),
            'exempt': sorted(m['id'] for m in exempt_members),
            'black_protected': sorted(m['id'] for m in black_prot),
            'pending_downgrade': sorted(m['id'] for m in pending_members),
        },
        'cost': {
            'current_monthly': cost_cur, 'protection_monthly': cost_prot, 'steady_monthly': cost_std,
            'steady_minus_current': round(cost_std - cost_cur, 2),
        },
        'edge_cases': [
            'M-0002尾款已付单只计尾款$15不计定金$15——定金时点口径',
            'M-0011四单同日触发RS-03会员级清零，阻断原可达金卡的升级',
            'M-0012退款率75%触发RS-05会员级清零，阻断原可达银卡的升级',
            'M-0013同地址4笔触发RS-01，仅异址1笔计入',
            'M-0014 PAY-POOL-07关联3会员触发RS-02，自有账户订单仍计入',
            'M-0015凑单$15剔除/$25计入——RS-04阈值边界',
            'M-0006冲刺7665<8000为降级候选但≥7200豁免线且3单→达标豁免',
            'M-0007冲刺7142<7200豁免线→待降级',
            'M-0008冲刺2693<2700(银卡门槛×90%)→待降级',
            'M-0010冲刺2921<3000门槛但≥2700豁免线且3单→达标豁免(保银卡)',
            'M-0009黑卡达成2025-06-15保底期内→黑卡保底不降级',
        ],
        'equations': {
            'act_gv': 'act_gv=计入实付×5+计入订单×15+活跃天数×4',
            'promo_gv': '冲刺GV=常规快照gvreg+act_gv',
            'cost': '月度成本=Σ等级人数×(0.5/3/8/18)',
            'orders': '%d=%d计入+%d剔除+%d取消' % (n_ord_total, int(n_ord_counted), n_ord_excluded, n_ord_cancel),
        },
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def main():
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    print('done tid=%s members=%d orders=%d upgrades=%d candidates=%d'
          % (TID, len(members), n_ord_total, move_cnt['升级'], move_cnt['降级候选']))


if __name__ == '__main__':
    main()
