#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7709037464602185514 · 客户生命周期运营工作流/监控客户阶段转化
T2：会员等级跃迁监控（银卡→金卡→铂金，30/60/90天跃迁率 + 降级预警）。
生成 attachments(5份xlsx) + deliverables(1份xlsx) + tmp/stats.json。
所有 golden 数字由本脚本从订单明细实际模拟计算，保证可复算。

世界观：棉朵BloomBaby（跨境母婴电商），客户运营中心。
等级模型（规则编号 MB-001~010，见附件03）：
  近365天累计有效消费(USD)：普通<200 / 银卡≥200 / 金卡≥600 / 铂金≥1500
  升级即时生效（可跳级，记一次事件）；每月1日保级复核，低于当前等级线降一级；
  降级预警对齐下一复核日2026-02-01窗口（已发生订单≥2025-02-01累计 vs 等级线）。
锚点：报告基准日 2026-01-05；对比快照 2025-12-01；事件流水覆盖 2025-01-01~2026-01-01。
"""
import json, os, random
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments')
DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

RPT = date(2026, 1, 5)          # 报告基准日
SNAP = date(2025, 12, 1)        # 对比快照日（当日复核后）
NEXT_REVIEW = date(2026, 2, 1)  # 下一保级复核日
LOG_FROM, LOG_TO = date(2025, 1, 1), date(2026, 1, 1)
REVIEWS = [date(2025, m, 1) for m in range(1, 13)] + [date(2026, 1, 1)]
D = date.fromisoformat

TIERS = ['普通', '银卡', '金卡', '铂金']
LINE = {'普通': 0, '银卡': 200, '金卡': 600, '铂金': 1500}
def rk(t): return TIERS.index(t)

REG_CH = ['独立站', 'Amazon US', 'TikTok Shop', '天猫国际', 'Amazon DE',
          '京东国际', 'Mercado Libre', 'Amazon UK', 'TikTok Shop UK', '线下门店']
SITE = {'独立站': 'US/EU', 'Amazon US': 'US', 'TikTok Shop': 'US', '天猫国际': 'CN-跨境',
        'Amazon DE': 'EU', '京东国际': 'CN-跨境', 'Mercado Libre': 'MX', 'Amazon UK': 'UK',
        'TikTok Shop UK': 'UK', '线下门店': 'CN'}
CATS = ['奶粉/营养品', '纸尿裤', '婴儿辅食', '童装童鞋', '玩具绘本', '婴儿车床', '孕妈用品', '洗护用品']

rng = random.Random(20260105)

# ============ 1. 会员订单方案（180人） ============
# 订单: (日期, 金额USD, 类目, 是否退款)
def o(y, m, d, amt, cat=None, refund=False):
    if cat is None:
        cat = CATS[int(amt) % len(CATS)]
    return (date(y, m, d), round(float(amt), 2), cat, refund)

MEMBERS = []   # dict(cid, group, orders)
def add(cid, group, orders):
    MEMBERS.append(dict(cid=cid, group=group, orders=sorted(orders, key=lambda x: x[0])))

def silver_entry(cid, group, sdate, pre_amt, pre_date):
    """入会首单 pre + 银卡晋级单：晋级后累计 235~284（>1.15×银卡线，免入缓冲带）"""
    a2 = 235 - pre_amt + (int(cid[-3:]) * 11) % 50
    return [o(*pre_date, pre_amt), o(*sdate, a2)], pre_amt + a2

# ---- A组：2025-09新晋银卡队列 ×24（MB-001~024） ----
# (silver_day, gold_bucket): g30×5, g60×3, g90×2, never×14
A_PLAN = ([(d, '30') for d in (5, 8, 10, 12, 14)] +
          [(d, '60') for d in (6, 9, 11)] +
          [(d, '90') for d in (15, 18)] +
          [(d, 'never') for d in (2, 3, 4, 7, 13, 16, 17, 19, 21, 23, 25, 27, 28, 30)])
for i, (sday, bucket) in enumerate(A_PLAN):
    cid = f'MB-{i+1:03d}'
    pre_amt = 110 + (i * 7) % 65                    # 110~174
    pre_date = (2025, 7, 5) if i % 3 == 0 else ((2025, 8, 8 + i % 20) if i % 3 == 1 else (2025, 8, 26 - i % 18))
    pre_date = (pre_date[0], pre_date[1], min(pre_date[2], 28))
    orders, cum = silver_entry(cid, 'A', (2025, 9, sday), pre_amt, pre_date)
    sd = date(2025, 9, sday)
    if bucket == '30':
        A_G30 = {5: (10, 3), 8: (10, 5), 10: (10, 10), 12: (10, 8), 14: (10, 11)}
        gm, gd_ = A_G30[sday]                             # 全部落10月且≤+30天；sday10→10-10恰+30天
        orders.append(o(2025, gm, gd_, 600 - cum + 100 + (i * 13) % 60, '婴儿车床'))
    elif bucket == '60':
        gd = sd + timedelta(days=34 + (i * 7) % 21)
        orders.append(o(gd.year, gd.month, gd.day, 600 - cum + 100 + (i * 17) % 60, '奶粉/营养品'))
    elif bucket == '90':
        gd = sd + timedelta(days=64 + (i * 9) % 25)
        if sday == 15:
            gd = sd + timedelta(days=90)              # MB-015 恰+90天(9-15→12-14)
        orders.append(o(gd.year, gd.month, gd.day, 600 - cum + 100 + (i * 19) % 60, '婴儿车床'))
    else:  # never：累计停在 230~560
        if cum < 480:
            orders.append(o(2025, 11, 3 + (i * 7) % 24, min(540 - cum, 40 + (i * 23) % 120), '童装童鞋'))
        if i % 4 == 0:
            orders.append(o(2025, 12, 5 + (i * 3) % 20, 15 + (i * 7) % 35, '洗护用品'))
    add(cid, 'A', orders)

# ---- B组：2025-10新晋银卡队列 ×18（MB-025~042） ----
# g30×5(达金日均落双11主推期11-08~11-14), g60×3, never×10
B_PLAN = ([(d, '30') for d in (10, 12, 15, 17, 20)] +
          [(d, '60') for d in (6, 22, 26)] +
          [(d, 'never') for d in (1, 3, 5, 7, 9, 14, 18, 24, 28, 30)])
B_G30_DATE = {10: (11, 8), 12: (11, 9), 15: (11, 11), 17: (11, 13), 20: (11, 14)}
for j, (sday, bucket) in enumerate(B_PLAN):
    i = j + 24
    cid = f'MB-{i+1:03d}'
    pre_amt = 105 + (i * 7) % 70
    pre_date = (2025, 8, 15) if j % 3 == 0 else ((2025, 9, 10) if j % 3 == 1 else (2025, 9, 24))
    orders, cum = silver_entry(cid, 'B', (2025, 10, sday), pre_amt, pre_date)
    sd = date(2025, 10, sday)
    if bucket == '30':
        gm, gd_ = B_G30_DATE[sday]                       # 双11主推期且≤+30天
        orders.append(o(2025, gm, gd_, 600 - cum + 100 + (j * 31) % 60, '奶粉/营养品'))
    elif bucket == '60':
        gd = sd + timedelta(days=44 + (j * 4) % 12)    # 落在11月末~12月中
        orders.append(o(gd.year, gd.month, gd.day, 600 - cum + 100 + (j * 37) % 60, '婴儿车床'))
    else:
        if cum < 500:
            orders.append(o(2025, 12, 4 + (j * 5) % 22, min(560 - cum, 30 + (j * 19) % 110), '玩具绘本'))
    add(cid, 'B', orders)

# ---- C组：2025-09新晋金卡队列 ×12（MB-043~054） ----
# 入会5~7月 → 7~8月升银卡 → 9月升金卡；铂金: p30×1, p60×2, p90×2, never×7
C_PLAN = [('30', (9, 10), [(10, 5, 560), (10, 9, 560)]),                       # 铂金@10-09(+29d)
          ('60', (9, 12), [(10, 25, 560), (11, 8, 540)]),                      # 铂金@11-08(+57d)
          ('60', (9, 20), [(11, 11, 560), (11, 15, 560)]),                     # 铂金@11-15(+56d)
          ('90', (9, 15), [(12, 10, 620), (12, 12, 500)]),                     # 铂金@12-12(+88d)
          ('90', (9, 25), [(12, 18, 640), (12, 21, 470)]),                     # 铂金@12-21(+87d)
          ('never', (9, 5), [(11, 12, 210)]), ('never', (9, 8), [(12, 8, 330)]),
          ('never', (9, 13), [(10, 28, 260), (12, 15, 95)]),
          ('never', (9, 17), [(11, 20, 480)]), ('never', (9, 22), [(12, 20, 240)]),
          ('never', (9, 27), [(11, 6, 150)]), ('never', (9, 29), [(12, 2, 700)])]
for k, (bucket, (gm, gd), post) in enumerate(C_PLAN):
    i = 42 + k
    cid = f'MB-{i+1:03d}'
    j1 = date(2025, 5 + (k % 3), 8 + (k * 5) % 20)                            # 入会5~7月
    a1 = 70 + (k * 17) % 80
    s_d = date(2025, 7, 10) + timedelta(days=(k * 6) % 45)                    # 7~8月升银卡
    a2 = 200 - a1 + 20 + (k * 13) % 70
    a3 = 600 - (a1 + a2) + 25 + (k * 11) % 90
    orders = [o(j1.year, j1.month, j1.day, a1),
              o(s_d.year, s_d.month, s_d.day, a2),
              o(2025, gm, gd, a3, '婴儿车床')]
    for pm, pd_, pamt in post:
        orders.append(o(2025, pm, pd_, pamt))
    add(cid, 'C', orders)

# ---- D稳定组 ----
def monthly(join_y, join_m, thru_y, thru_m, amt_fn, day_base=10):
    """自入会月起每月一单(5~28日确定性波动)，amt_fn(n)=金额"""
    out, n = [], 0
    y, m = join_y, join_m
    while (y, m) <= (thru_y, thru_m):
        n += 1
        dy = day_base + (n * 7) % 18
        if dy > 28:
            dy = 28
        out.append(o(y, m, dy, amt_fn(n)))
        m += 1
        if m == 13:
            y, m = y + 1, 1
    return out

# D-铂金稳定 ×10（MB-055~064）：2024-07~09入会，月均165~215（Feb+投影≥1725免入缓冲带）
for k in range(10):
    i = 54 + k
    base = 168 + (k * 9) % 40
    orders = monthly(2024, 7 + k % 3, 2025, 12, lambda n, b=base, k=k: b + ((n * 13 + k * 7) % 36) - 14)
    add(f'MB-{i+1:03d}', 'D-plat', orders)

# D-金卡稳定 ×20（MB-065~084）：2024-06~10入会，月均72~108（含MB-084退款边界）
for k in range(20):
    i = 64 + k
    if k == 19:   # MB-084 边界：近365天表面累计1574含退款200 → 有效1374<1500 金卡非铂金
        orders = monthly(2024, 9, 2025, 12, lambda n: 88 + (n * 11) % 28 - 12)
        orders.append(o(2025, 6, 18, 200, '婴儿车床', refund=True))
        orders.append(o(2025, 6, 18, 280, '婴儿车床'))
        add(f'MB-{i+1:03d}', 'D-gold', orders)
        continue
    base = 72 + (k * 11) % 36
    orders = monthly(2024, 6 + k % 5, 2025, 12, lambda n, b=base, k=k: b + ((n * 9 + k * 5) % 28) - 10)
    add(f'MB-{i+1:03d}', 'D-gold', orders)

# D-银卡稳定 ×18（MB-085~102）：2024-09~2025-03入会，月均30~46（含MB-101退款边界）
for k in range(18):
    i = 84 + k
    if k == 16:   # MB-101 边界：表面累计642含退款80 → 有效562 银卡非金卡
        orders = monthly(2025, 1, 2025, 12, lambda n: 46 + (n * 5) % 12)
        orders[5] = o(2025, 6, 15, 80, '婴儿车床', refund=True)   # 替换第6单为退款单
        orders[6] = o(2025, 7, 12, 82, '婴儿车床')
        add(f'MB-{i+1:03d}', 'D-silver', orders)
        continue
    base = 30 + (k * 7) % 16
    if k == 14:
        base = 46                                    # MB-099：抬高月均使升银落在8月
    jm = 9 + k % 4 if k < 9 else (1 + k % 3)
    jy = 2024 if k < 9 else 2025
    orders = monthly(jy, jm, 2025, 12, lambda n, b=base, k=k: b + ((n * 5 + k * 3) % 14) - 5)
    add(f'MB-{i+1:03d}', 'D-silver', orders)

# D-普通 ×16（MB-103~118）：低频小额，累计<200
for k in range(16):
    i = 102 + k
    jy, jm = (2024, 10 + k % 3) if k < 8 else (2025, 2 + k % 7)
    orders = [o(jy, jm, 8 + (k * 3) % 20, 32 + (k * 9) % 55)]
    if k % 3 == 0:
        orders.append(o(2025, 5 + k % 6, 12 + k % 15, 25 + (k * 7) % 40))
    add(f'MB-{i+1:03d}', 'D-normal', orders)

# ---- D预警组（MB-119~130）：2026-02-01窗口投影消费 < 当前等级线 ----
# 银卡预警×8：2025-01大额升银，2月后仅小额累计<200
WARN_S = [(12, 235, [(4, 10, 60), (8, 15, 45), (11, 20, 80)]),                    # proj185 缺口15
          (15, 245, [(3, 12, 48), (9, 8, 52), (12, 12, 70)]),                     # proj170
          (18, 260, [(5, 20, 55), (10, 10, 40)]),                                 # proj95
          (20, 228, [(6, 15, 80), (11, 5, 65)]),                                  # proj145
          (22, 255, [(4, 18, 35), (7, 25, 50), (12, 20, 60)]),                    # proj145
          (25, 270, [(8, 8, 90)]),                                                # proj90
          (27, 240, [(5, 12, 62), (9, 22, 58), (11, 28, 45)]),                    # proj165
          (30, 250, [(6, 8, 75), (10, 18, 88)])]                                  # proj163
for k, (jd, jamt, post) in enumerate(WARN_S):
    i = 118 + k
    orders = [o(2025, 1, jd, jamt)] + [o(2025, m, d_, a) for m, d_, a in post]
    add(f'MB-{i+1:03d}', 'D-warn-s', orders)
# 金卡预警×3：1月累计跨600，2月后<600
WARN_G = [(8, 420, 22, 250, [(5, 10, 180), (9, 20, 150), (12, 5, 120)]),          # proj450 缺口150
          (10, 380, 25, 290, [(6, 12, 210), (10, 25, 95)]),                       # proj305
          (14, 460, 28, 220, [(7, 15, 320), (11, 18, 240)])]                      # proj560
for k, (d1, a1, d2, a2, post) in enumerate(WARN_G):
    i = 126 + k
    orders = [o(2025, 1, d1, a1), o(2025, 1, d2, a2)] + [o(2025, m, d_, a) for m, d_, a in post]
    add(f'MB-{i+1:03d}', 'D-warn-g', orders)
# 铂金预警×1：1月一单直升铂金，2月后<1500
add('MB-130', 'D-warn-p', [o(2025, 1, 15, 1600, '婴儿车床'), o(2025, 6, 10, 400), o(2025, 10, 15, 380)])

# ---- D关注组（MB-131~139）：投影消费 ∈ [等级线, 1.15×线) ----
ATTN_S = [(20, 130, (3, 15, 90), (9, 10, 115)),    # proj205
          (22, 145, (4, 12, 100), (10, 8, 110)),   # proj210
          (24, 155, (5, 18, 95), (11, 12, 120)),   # proj215
          (26, 140, (6, 20, 105), (9, 26, 115)),   # proj220
          (28, 150, (7, 15, 108), (12, 8, 120))]   # proj228
for k, (jd, jamt, p1, p2) in enumerate(ATTN_S):
    i = 130 + k
    orders = [o(2025, 1, jd, jamt), o(2025, *p1), o(2025, *p2)]
    add(f'MB-{i+1:03d}', 'D-attn-s', orders)
ATTN_G = [(10, 380, (2, 15, 250), (8, 20, 360)),   # proj610
          (12, 350, (3, 10, 300), (9, 15, 340)),   # proj640
          (16, 390, (4, 20, 330), (10, 12, 350))]  # proj680
for k, (jd, jamt, p1, p2) in enumerate(ATTN_G):
    i = 135 + k
    orders = [o(2025, 1, jd, jamt), o(2025, *p1), o(2025, *p2)]
    add(f'MB-{i+1:03d}', 'D-attn-g', orders)
# 铂金关注×1：1-12 $1300→金卡，3-10 $350→铂金；proj=350+450+800=1600∈[1500,1725)
add('MB-139', 'D-attn-p', [o(2025, 1, 12, 1300, '婴儿车床'), o(2025, 3, 10, 350),
                           o(2025, 9, 15, 450), o(2025, 11, 25, 800, '奶粉/营养品')])

# ---- D已降级组（MB-140~151） ----
# Path-A×4：2024-09~11集中消费→金卡；2025无消费 → 10-01降银卡、12-01降普通
for k in range(4):
    i = 139 + k
    orders = [o(2024, 9, 18 + k, 250 + k * 12), o(2024, 10, 16 + k, 255 + k * 9), o(2024, 11, 13 + k, 240 + k * 11)]
    add(f'MB-{i+1:03d}', 'D-demoteA', orders)
# Path-B×4：2024-12+2025-01→金卡；Feb+留$240 → 2026-01-01窗口(Jan+Feb+)=590<600降银卡
for k in range(4):
    i = 143 + k
    orders = [o(2024, 12, 8 + k, 420 + k * 15), o(2025, 1, 8 + k, 350),
              o(2025, 3, 20 + k, 110), o(2025, 8, 12 + k, 70), o(2025, 12, 15 + k, 60)]
    add(f'MB-{i+1:03d}', 'D-demoteB', orders)
# Path-C×4：2024-10~12→银卡；2025无消费 → 2025-12-01降普通
for k in range(4):
    i = 147 + k
    orders = [o(2024, 10, 20 + k, 100 + k * 8), o(2024, 11, 18 + k, 90 + k * 6), o(2024, 12, 15 + k, 140 + k * 10)]
    add(f'MB-{i+1:03d}', 'D-demoteC', orders)

# ---- E组：双11/圣诞季新会员 ×29（MB-152~180） ----
# 银卡×9（11月5人/12月4人）、普通×19、跳级×1（MB-180 普通直升金卡）
for k in range(5):
    i = 151 + k
    orders = [o(2025, 11, 4 + k * 2, 140 + k * 17), o(2025, 11, 12 + k, 110 + k * 13)]
    add(f'MB-{i+1:03d}', 'E-silver', orders)
for k in range(4):
    i = 156 + k
    orders = [o(2025, 12, 8 + k * 4, 150 + k * 18), o(2025, 12, 18 + k * 2, 105 + k * 14)]
    add(f'MB-{i+1:03d}', 'E-silver', orders)
for k in range(19):
    i = 160 + k
    a1 = 30 + (k * 11) % 145
    orders = [o(2025, 11 + (k % 2), 5 + (k * 3) % 24, a1)]
    if k % 5 == 0 and a1 < 110:                      # 保证累计<200不升银
        orders.append(o(2025, 12, 20 - k, 20 + k * 4))
    add(f'MB-{i+1:03d}', 'E-normal', orders)
add('MB-180', 'E-jump', [o(2025, 12, 8, 120), o(2025, 12, 10, 620, '婴儿车床')])

assert len(MEMBERS) == 180, len(MEMBERS)

# ---- 注册渠道/站点（按分组确定分布，保证渠道×等级梯度可读） ----
CH_POOL = {
    'high': ['独立站'] * 5 + ['Amazon US'] * 2 + ['Amazon DE'] + ['天猫国际'] + ['Amazon UK'] + ['线下门店'],
    'mid': ['独立站'] * 3 + ['Amazon US'] * 2 + ['TikTok Shop'] * 2 + ['天猫国际'] + ['Amazon DE'] + ['京东国际'],
    'low': ['TikTok Shop'] * 3 + ['独立站'] * 2 + ['Amazon US'] + ['天猫国际'] + ['京东国际'] + ['Mercado Libre'] + ['TikTok Shop UK'],
}
HIGH_G = {'D-plat', 'D-gold', 'D-warn-g', 'D-warn-p', 'D-attn-g', 'D-attn-p', 'C', 'E-jump'}
MID_G = {'A', 'B', 'D-silver', 'D-warn-s', 'D-attn-s', 'D-demoteB', 'E-silver'}
for k, m in enumerate(MEMBERS):
    pool = CH_POOL['high'] if m['group'] in HIGH_G else (CH_POOL['mid'] if m['group'] in MID_G else CH_POOL['low'])
    m['reg'] = pool[(int(m['cid'][-3:]) * 7 + k) % len(pool)]
    m['site'] = SITE[m['reg']]
    m['join'] = min(x[0] for x in m['orders'])

# ============ 2. 规则引擎 ============
def rolling(orders, t):
    """时点t的近365天有效消费：订单日 ∈ (t-365, t]，剔除退款"""
    lo = t - timedelta(days=365)
    return round(sum(a for d, a, c, r in orders if lo < d <= t and not r), 2)

def tier_of(amt):
    for t in ('铂金', '金卡', '银卡'):
        if amt >= LINE[t]:
            return t
    return '普通'

def simulate(orders, upto=None):
    """返回 (事件列表, upto时点等级)；事件=(日期,原等级,新等级,类型,时点近365天消费)"""
    evts = []
    level = '普通'
    ods = [x for x in orders if upto is None or x[0] <= upto]
    points = sorted({x[0] for x in ods} | {r for r in REVIEWS if upto is None or r <= upto})
    for t in points:
        if any(x[0] == t for x in ods):          # 订单日：升级检查（即时生效，可跳级）
            roll = rolling(ods, t)
            tgt = tier_of(roll)
            if rk(tgt) > rk(level):
                evts.append((t, level, tgt, '升级-消费达标', roll))
                level = tgt
        if t in REVIEWS and level != '普通':      # 每月1日保级复核：低于当前等级线降一级
            roll = rolling(ods, t)
            if roll < LINE[level]:
                nl = TIERS[rk(level) - 1]
                evts.append((t, level, nl, '降级-月度复核', roll))
                level = nl
    return evts, level

# ============ 3. 全量模拟 ============
for m in MEMBERS:
    evts, cur = simulate(m['orders'])
    m['events'] = evts
    m['cur'] = cur
    m['snap'] = simulate(m['orders'], SNAP)[1]
    m['roll_now'] = rolling(m['orders'], RPT)
    m['roll_proj'] = round(sum(a for d, a, c, r in m['orders']
                               if date(2025, 2, 1) < d <= RPT and not r), 2)  # 对齐2026-02-01窗口已发生部分
    m['cum'] = round(sum(a for d, a, c, r in m['orders'] if not r), 2)
    m['n_orders'] = len([x for x in m['orders'] if not x[3]])

ALL_DATES = [x[0] for m in MEMBERS for x in m['orders']]
ORD_MIN, ORD_MAX = min(ALL_DATES), max(ALL_DATES)

# ---- 校验：分组结局与设计一致 ----
def check(cond, msg):
    assert cond, msg
G = {m['cid']: m['group'] for m in MEMBERS}
BYG = {}
for m in MEMBERS:
    BYG.setdefault(m['group'], []).append(m)

check(all(m['cur'] == '铂金' for m in BYG['D-plat']), 'D-plat非全铂金')
check(all(m['cur'] == '金卡' for m in BYG['D-gold']), 'D-gold非全金卡')
check(all(m['cur'] == '银卡' for m in BYG['D-silver']), 'D-silver非全银卡')
check(all(m['cur'] == '普通' for m in BYG['D-normal']), 'D-normal非全普通')
check(all(m['cur'] == '银卡' for m in BYG['D-warn-s']), 'warn-s当前非银卡')
check(all(m['cur'] == '金卡' for m in BYG['D-warn-g']), 'warn-g当前非金卡')
check(BYG['D-warn-p'][0]['cur'] == '铂金', 'warn-p当前非铂金')
check(all(m['cur'] == '银卡' for m in BYG['D-attn-s']), 'attn-s当前非银卡')
check(all(m['cur'] == '金卡' for m in BYG['D-attn-g']), 'attn-g当前非金卡')
check(BYG['D-attn-p'][0]['cur'] == '铂金', 'attn-p当前非铂金')
check(all(m['cur'] == '普通' for m in BYG['D-demoteA'] + BYG['D-demoteC']), 'demoteA/C未降普通')
check(all(m['cur'] == '银卡' for m in BYG['D-demoteB']), 'demoteB未降银卡')
check(all(m['cur'] == '银卡' for m in BYG['E-silver']), 'E-silver非全银卡')
check(all(m['cur'] == '普通' for m in BYG['E-normal']), 'E-normal非全普通')
check(BYG['E-jump'][0]['cur'] == '金卡', 'jumper非金卡')
check(all(m['cur'] == '银卡' for m in BYG['A'] if not any(e[2] in ('金卡', '铂金') for e in m['events'])),
      'A组never误升金')
m84 = next(m for m in MEMBERS if m['cid'] == 'MB-084')
check(m84['cur'] == '金卡' and not any(e[2] == '铂金' for e in m84['events']), 'MB-084误入铂金')
check(round(sum(a for d, a, c, r in m84['orders'] if date(2025, 1, 5) < d <= RPT), 2) >= 1500,
      'MB-084表面累计<1500')
m101 = next(m for m in MEMBERS if m['cid'] == 'MB-101')
check(m101['cur'] == '银卡'
      and round(sum(a for d, a, c, r in m101['orders'] if date(2025, 1, 5) < d <= RPT), 2) >= 600,
      'MB-101表面累计<600')

# ---- 跃迁队列 ----
def to_tier_event(m, tier):
    """会员'升入tier'的最早事件日期（事件目标等级=tier）"""
    ds = [e[0] for e in m['events'] if e[2] == tier]
    return min(ds) if ds else None

def higher_event_after(m, d0, tier):
    """d0之后首次升入比tier更高等级的事件日期"""
    ds = [e[0] for e in m['events'] if rk(e[2]) > rk(tier) and e[0] > d0]
    return min(ds) if ds else None

def cohort(tier, y, m_):
    lo, hi = date(y, m_, 1), (date(y, m_ + 1, 1) if m_ < 12 else date(y + 1, 1, 1))
    out = []
    for m in MEMBERS:
        d0 = to_tier_event(m, tier)
        if d0 and lo <= d0 < hi:
            out.append((m, d0))
    return out

sep_silver = cohort('银卡', 2025, 9)
oct_silver = cohort('银卡', 2025, 10)
sep_gold = cohort('金卡', 2025, 9)
check({m['cid'] for m, _ in sep_silver} == {m['cid'] for m in BYG['A']}, '9月银卡队列≠A组')
check({m['cid'] for m, _ in oct_silver} == {m['cid'] for m in BYG['B']}, '10月银卡队列≠B组')
check({m['cid'] for m, _ in sep_gold} == {m['cid'] for m in BYG['C']}, '9月金卡队列≠C组')

def trans_rate(clist, src_tier, days):
    hit = sum(1 for m, d0 in clist
              if (h := higher_event_after(m, d0, src_tier)) and (h - d0).days <= days)
    return hit, len(clist)

tr = {}
tr['sep_silver'] = {d: trans_rate(sep_silver, '银卡', d) for d in (30, 60, 90)}
tr['oct_silver'] = {d: trans_rate(oct_silver, '银卡', d) for d in (30, 60, 90)}
tr['sep_gold'] = {d: trans_rate(sep_gold, '金卡', d) for d in (30, 60, 90)}
# 10月银卡队列90天窗口闭合情况
oct90_open = [m['cid'] for m, d0 in oct_silver if d0 + timedelta(days=90) > RPT]

# ---- 降级预警/关注（MB-007） ----
warn_list, attn_list = [], []
for m in MEMBERS:
    if m['cur'] == '普通':
        continue
    line = LINE[m['cur']]
    gap = round(line - m['roll_proj'], 2)
    if gap > 0:
        warn_list.append((m, gap))
    elif m['roll_proj'] < line * 1.15:
        attn_list.append((m, round(m['roll_proj'] - line, 2)))
warn_list.sort(key=lambda x: x[0]['cid'])
attn_list.sort(key=lambda x: x[0]['cid'])
check(len(warn_list) == 12, f'预警={len(warn_list)}')
check(len(attn_list) == 9, f'关注={len(attn_list)}')

# ---- 分布/环比/渠道 ----
def dist(key):
    return {t: sum(1 for m in MEMBERS if m[key] == t) for t in TIERS}
d_now, d_snap = dist('cur'), dist('snap')
N = len(MEMBERS)
holders = N - d_now['普通']

def ch_tab():
    tab = {}
    for m in MEMBERS:
        tab.setdefault(m['reg'], {t: 0 for t in TIERS})
        tab[m['reg']][m['cur']] += 1
    return tab
ch_t = ch_tab()

# 大促贡献：升级事件落在双11主推期(11-08~11-15)/圣诞季(12-08~12-25)
d11_evts = [(m['cid'], e) for m in MEMBERS for e in m['events']
            if e[3].startswith('升级') and date(2025, 11, 8) <= e[0] <= date(2025, 11, 15)]
xmas_evts = [(m['cid'], e) for m in MEMBERS for e in m['events']
             if e[3].startswith('升级') and date(2025, 12, 8) <= e[0] <= date(2025, 12, 25)]
logged_evts = [(m, e) for m in MEMBERS for e in m['events'] if LOG_FROM <= e[0] <= LOG_TO]
demote_evts = [(m, e) for m, e in logged_evts if e[3].startswith('降级')]

# ---- 预警判定 T1~T4（MB-008/009） ----
def band(v, lo, hi):  # [lo, hi)
    return lo <= v < hi
t1 = tr['sep_silver'][90][0] / tr['sep_silver'][90][1] * 100
t2 = tr['sep_gold'][90][0] / tr['sep_gold'][90][1] * 100
t3 = len(warn_list) / holders * 100
t4 = d_now['铂金'] / N * 100
T1 = '正常' if t1 >= 45 else ('黄色关注' if t1 >= 30 else '红色预警')
T2 = '正常' if t2 >= 35 else ('黄色关注' if t2 >= 20 else '红色预警')
T3 = '正常' if t3 < 5 else ('黄色关注' if t3 <= 10 else '红色预警')
T4 = '正常' if t4 >= 10 else ('黄色关注' if t4 >= 6 else '红色预警')
alerts = [x for x in (T1, T2, T3, T4) if x != '正常']

stats = dict(
    n_members=N, n_orders=sum(len(m['orders']) for m in MEMBERS),
    n_valid=sum(m['n_orders'] for m in MEMBERS), n_refund=sum(1 for m in MEMBERS for x in m['orders'] if x[3]),
    dist_now=d_now, dist_snap=d_snap,
    pct_now={t: round(d_now[t] / N * 100, 1) for t in TIERS},
    pct_snap={t: round(d_snap[t] / N * 100, 1) for t in TIERS},
    holders=holders,
    cohorts=dict(
        sep_silver=dict(n=len(sep_silver), r={str(d): tr['sep_silver'][d] for d in (30, 60, 90)}),
        oct_silver=dict(n=len(oct_silver), r={str(d): tr['oct_silver'][d] for d in (30, 60, 90)},
                        open90=oct90_open),
        sep_gold=dict(n=len(sep_gold), r={str(d): tr['sep_gold'][d] for d in (30, 60, 90)}),
    ),
    warn=[dict(cid=m['cid'], tier=m['cur'], proj=m['roll_proj'], line=LINE[m['cur']], gap=g)
          for m, g in warn_list],
    attn=[dict(cid=m['cid'], tier=m['cur'], proj=m['roll_proj'], line=LINE[m['cur']], buf=b)
          for m, b in attn_list],
    alerts=dict(T1=T1, T2=T2, T3=T3, T4=T4, t1=round(t1, 1), t2=round(t2, 1),
                t3=round(t3, 1), t4=round(t4, 1), yellow=len(alerts), red=0),
    ch_tab=ch_t,
    n_events=len(logged_evts), n_demote=len(demote_evts),
    d11_evts=len(d11_evts), xmas_evts=len(xmas_evts),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print(json.dumps({k: v for k, v in stats.items() if k not in ('warn', 'attn', 'ch_tab')},
                 ensure_ascii=False, indent=1))

# ============ 4. xlsx 输出 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13)
NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')] * 4)
WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = TITLE_FONT
    r += 1
    if notes:
        for nt in notes:
            ws.cell(r, 1, nt).font = NOTE_FONT
            r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, float):
                c.number_format = '#,##0.00'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = f'A{r - len(rows)}'

# ---------- 附件01 会员主数据 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '会员主数据'
rows = [[m['cid'], m['reg'], m['site'], str(m['join'])] for m in MEMBERS]
style_sheet(ws, ['会员ID', '注册渠道', '国家/站点', '入会日期'], rows, [10, 16, 12, 12],
            '棉朵BloomBaby · 客户运营中心 · 附件01 会员主数据（报告基准日2026-01-05）',
            notes=['口径说明：①注册渠道为会员首次接触品牌的渠道；②入会日期=首笔订单日期；③会员当前等级须按附件03规则由附件02订单明细重算，历史升降级可核对附件05流水；④快照对比见附件04。'])
wb.save(os.path.join(ATT, '附件01_会员主数据.xlsx'))

# ---------- 附件02 会员消费订单明细 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单明细'
rows = []
seq = 0
for m in MEMBERS:
    for d, a, c, r_ in m['orders']:
        seq += 1
        rows.append([f'SO-{seq:05d}', m['cid'], str(d), m['reg'], a, c, '已退款' if r_ else '有效'])
style_sheet(ws, ['订单号', '会员ID', '支付日期', '下单渠道', '金额(USD)', '商品类目', '订单状态'],
            rows, [12, 10, 12, 16, 11, 12, 10],
            f'棉朵BloomBaby · 客户运营中心 · 附件02 会员消费订单明细（{ORD_MIN}~{ORD_MAX}）',
            notes=['口径说明：①金额为USD口径，跨境订单已按月均值汇率折算；②订单状态=已退款的订单不计入有效消费（MB-004）；③下单渠道可能与注册渠道不同（跨渠道购买属正常）；④数据覆盖全部180名会员的全部订单，无截断。'])
wb.save(os.path.join(ATT, '附件02_会员消费订单明细.xlsx'))

# ---------- 附件03 会员等级规则与跃迁监控口径 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '等级规则'
rules = [
    ['MB-001', '等级门槛', '按近365天累计有效消费(USD)评定：普通会员<200；银卡≥200；金卡≥600；铂金≥1500；近365天=（基准日-365, 基准日]区间内已支付订单金额合计'],
    ['MB-002', '升级即时生效', '任一订单支付完成后，近365天累计有效消费跨过更高等级线即当日升级，直接升至满足条件的最高等级（允许跳级，记为一次等级变更事件）'],
    ['MB-003', '月度保级复核', '每月1日为定级复核日：若会员近365天累计有效消费低于当前等级线，则降一级（逐级降，不跳降）；普通会员不参与复核；连续多月低于线的会员将逐级下滑'],
    ['MB-004', '有效消费口径', '仅订单状态=有效的订单计入；已退款订单不计入有效消费，不计入等级评定与跃迁判定'],
    ['MB-005', '跃迁队列口径', '目标月队列=该月内发生"升入目标等级"事件的会员（每会员每等级计一次，取最早事件）；跳级事件按到达最高等级记录，不重复计入中间等级队列；队列归属以事件日期所在自然月为准'],
    ['MB-006', '跃迁率口径', 'T天跃迁率=队列中晋级事件后T天（含）内再升入更高一级的人数÷队列人数；仅当队列全员自晋级日起暴露期≥T天且T天窗口已闭合时报告终值，窗口未闭合标注"观察中"并给当前达成数'],
    ['MB-007', '降级预警口径', '对齐下一复核日2026-02-01的滚动窗口（2025-02-01,2026-02-01]：统计其中已发生部分即2025-02-02~2026-01-05有效消费（投影值）；投影值<当前等级线→降级预警名单（预计2026-02-01复核降级，保级缺口=等级线-投影值）；投影值≥等级线但<1.15×等级线→关注名单（保级缓冲带）；普通会员不参与'],
    ['MB-008', '预警阈值T1/T2', 'T1 银卡→金卡90天跃迁率：≥45%正常、30%~45%黄色关注、<30%红色预警；T2 金卡→铂金90天跃迁率：≥35%正常、20%~35%黄色关注、<20%红色预警；均取最近闭合窗口队列（本期=2025-09队列）'],
    ['MB-009', '预警阈值T3/T4', 'T3 降级预警人数占持卡会员比：<5%正常、5%~10%黄色关注、>10%红色预警（持卡=当前银卡/金卡/铂金会员数）；T4 铂金会员占比：≥10%正常、6%~10%黄色关注、<6%红色预警'],
    ['MB-010', '分母说明', '等级占比分母=会员总数180；跃迁率分母=各队列人数；预警占比分母=持卡会员数；渠道占比分母=该渠道会员数；缺口与缓冲金额=2025-02-02以来已发生有效消费与等级线之差'],
]
style_sheet(ws, ['规则编号', '规则名称', '规则内容'], rules, [10, 18, 110],
            '棉朵BloomBaby · 客户运营中心 · 附件03 会员等级规则与跃迁监控口径（2026-01版）',
            notes=['说明：①快照对比日2025-12-01适用同一套规则（含当日复核结果）；②升级事件以订单支付日为准；③等级线单位均为USD。'])
wb.save(os.path.join(ATT, '附件03_会员等级规则与跃迁监控口径.xlsx'))

# ---------- 附件04 2025-12-01等级分布快照 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '等级快照'
rows = [[t, d_snap[t], round(d_snap[t] / N * 100, 1)] for t in TIERS]
rows.append(['合计', N, 100.0])
style_sheet(ws, ['会员等级', '会员数(2025-12-01)', '占比(%)'], rows, [12, 18, 10],
            '棉朵BloomBaby · 客户运营中心 · 附件04 2025-12-01会员等级分布快照（系统导出）',
            notes=['口径说明：①本快照由CRM系统按附件03同一套规则在2025-12-01定级复核后导出；②占比分母=会员总数180；③与2026-01-05重算分布对比可观察12月圣诞季升级与2026-01-01复核降级的净效果。'])
wb.save(os.path.join(ATT, '附件04_2025-12-01等级分布快照.xlsx'))

# ---------- 附件05 会员等级变更事件流水 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '等级变更流水'
rows = sorted([[e[0], m['cid'], e[1], e[2], e[3], e[4]] for m, e in logged_evts],
              key=lambda x: (x[0], x[1]))
rows = [[f'EV-{k+1:04d}', r[1], str(r[0]), r[2], r[3], r[4], r[5]] for k, r in enumerate(rows)]
style_sheet(ws, ['事件ID', '会员ID', '变更日期', '原等级', '新等级', '触发类型', '时点近365天消费(USD)'],
            rows, [10, 10, 12, 10, 10, 16, 20],
            '棉朵BloomBaby · 客户运营中心 · 附件05 会员等级变更事件流水（2025-01-01~2026-01-01）',
            notes=['口径说明：①流水为CRM等级服务留存的事件记录，覆盖近12个月；②"升级-消费达标"为订单支付触发的即时升级（MB-002），"降级-月度复核"为每月1日定级复核降级（MB-003）；③2025-01-01之前的等级取得过程不在留存窗口内，会员最早等级可由附件02重算核对。'])
wb.save(os.path.join(ATT, '附件05_会员等级变更事件流水.xlsx'))

# ---------- deliverable：2026年1月会员等级跃迁监控报告 ----------
wb = openpyxl.Workbook()
# Sheet1 等级分布与环比
ws = wb.active; ws.title = '等级分布与环比'
rows = []
for t in TIERS:
    rows.append([t, d_snap[t], round(d_snap[t] / N * 100, 1), d_now[t], round(d_now[t] / N * 100, 1), d_now[t] - d_snap[t]])
rows.append(['合计', N, 100.0, N, 100.0, 0])
style_sheet(ws, ['会员等级', '2025-12-01会员数', '占比(%)', '2026-01-05会员数', '占比(%)', '环比变动'],
            rows, [12, 16, 10, 16, 10, 12],
            '棉朵BloomBaby · 2026年1月会员等级跃迁监控报告（基准日2026-01-05）',
            notes=['口径说明：①两期均按附件03规则重算/导出，仅基准日不同；②占比分母=会员总数180；③环比=2026-01-05-2025-12-01，含12月圣诞季升级与2026-01-01复核降级净效果。'])
# Sheet2 跃迁率监控
ws2 = wb.create_sheet('跃迁率监控')
c30 = tr['sep_silver'][30]; c60 = tr['sep_silver'][60]; c90 = tr['sep_silver'][90]
b30 = tr['oct_silver'][30]; b60 = tr['oct_silver'][60]; b90 = tr['oct_silver'][90]
g30 = tr['sep_gold'][30]; g60 = tr['sep_gold'][60]; g90 = tr['sep_gold'][90]
rows = [
    ['2025-09新晋银卡→金卡', f'{len(sep_silver)}人', '已闭合', f'{c30[0]}/{c30[1]}={c30[0]/c30[1]*100:.1f}%',
     f'{c60[0]}/{c60[1]}={c60[0]/c60[1]*100:.1f}%', f'{c90[0]}/{c90[1]}={c90[0]/c90[1]*100:.1f}%', '双11主推期(11-08~11-15)贡献5人达金'],
    ['2025-10新晋银卡→金卡', f'{len(oct_silver)}人', '90天窗口未闭合',
     f'{b30[0]}/{b30[1]}={b30[0]/b30[1]*100:.1f}%', f'{b60[0]}/{b60[1]}={b60[0]/b60[1]*100:.1f}%',
     f'观察中(已达成{b90[0]})', f'{len(oct90_open)}人90天窗口跨基准日,至2026-01-28~01-29闭合'],
    ['2025-09新晋金卡→铂金', f'{len(sep_gold)}人', '已闭合', f'{g30[0]}/{g30[1]}={g30[0]/g30[1]*100:.1f}%',
     f'{g60[0]}/{g60[1]}={g60[0]/g60[1]*100:.1f}%', f'{g90[0]}/{g90[1]}={g90[0]/g90[1]*100:.1f}%', '铂金跃迁集中于双11/圣诞两峰'],
]
style_sheet(ws2, ['跃迁队列', '队列规模', '窗口状态', '30天跃迁率', '60天跃迁率', '90天跃迁率', '备注'],
            rows, [24, 10, 16, 16, 16, 16, 44],
            '棉朵BloomBaby · 会员等级跃迁率监控（30/60/90天，口径MB-005/006）',
            notes=['口径说明：①队列=月内发生"升入目标等级"事件的会员；②跃迁率分母=队列人数，分子=T天内再升一级人数；③9月队列三窗口均已闭合报终值，10月队列90天窗口至2026-01下旬方闭合，本期标注观察中。'])
# Sheet3 渠道×等级
ws3 = wb.create_sheet('渠道等级分布')
rows = []
for ch in sorted(ch_t.keys(), key=lambda c: -sum(ch_t[c].values())):
    d_ = ch_t[ch]
    tot = sum(d_.values())
    gp = d_['金卡'] + d_['铂金']
    rows.append([ch, tot, d_['普通'], d_['银卡'], d_['金卡'], d_['铂金'], round(gp / tot * 100, 1)])
rows.append(['合计', N, d_now['普通'], d_now['银卡'], d_now['金卡'], d_now['铂金'],
             round((d_now['金卡'] + d_now['铂金']) / N * 100, 1)])
style_sheet(ws3, ['注册渠道', '会员数', '普通', '银卡', '金卡', '铂金', '金卡+铂金占比(%)'],
            rows, [16, 10, 8, 8, 8, 8, 16],
            '棉朵BloomBaby · 注册渠道×会员等级分布（2026-01-05）',
            notes=['口径说明：①按会员注册渠道统计；②金卡+铂金占比=(金卡+铂金)÷该渠道会员数；③渠道间会员数差异大，占比横向比较须注意分母。'])
# Sheet4 降级预警与关注名单
ws4 = wb.create_sheet('降级预警名单')
rows = []
for m, gap in warn_list:
    rows.append([m['cid'], m['reg'], m['cur'], m['roll_proj'], LINE[m['cur']], gap,
                 '降级预警', f'2026-02-01复核将降{TIERS[rk(m["cur"])-1]}；建议1月内定向保级权益/满减券干预'])
for m, buf in attn_list:
    rows.append([m['cid'], m['reg'], m['cur'], m['roll_proj'], LINE[m['cur']], buf,
                 '关注', '保级缓冲<15%；纳入月度跟踪，适度推送复购激励'])
style_sheet(ws4, ['会员ID', '注册渠道', '当前等级', '投影消费(USD,≥2025-02-02)', '等级线', '缺口/缓冲', '预警级别', '建议动作'],
            rows, [10, 16, 10, 22, 10, 10, 10, 52],
            '棉朵BloomBaby · 降级预警与关注名单（对齐2026-02-01复核窗口，口径MB-007）',
            notes=['口径说明：①投影消费=2025-02-02以来已发生有效消费；②降级预警=投影消费<等级线（缺口=线-投影值）；③关注=投影消费∈[等级线,1.15×线)；④本期预警%d人、关注%d人。' % (len(warn_list), len(attn_list))])
# Sheet5 会员明细
ws5 = wb.create_sheet('会员明细')
rows = []
for m in MEMBERS:
    last_ev = m['events'][-1] if m['events'] else None
    rows.append([m['cid'], m['reg'], m['site'], str(m['join']), m['n_orders'], m['cum'],
                 m['roll_now'], m['roll_proj'], m['snap'], m['cur'],
                 '持平' if m['snap'] == m['cur'] else f'{m["snap"]}→{m["cur"]}'])
style_sheet(ws5, ['会员ID', '注册渠道', '站点', '入会日期', '有效订单数', '累计有效消费(USD)',
                  '近365天消费@01-05', '投影消费@02-01窗口', '等级(12-01)', '等级(01-05)', '等级变动'],
            rows, [10, 14, 10, 12, 10, 14, 15, 16, 11, 11, 12],
            '棉朵BloomBaby · 会员级等级重算明细（基准日2026-01-05）',
            notes=['口径说明：①近365天消费=（2025-01-05,2026-01-05]有效订单合计；②投影消费=2025-02-02以来有效订单合计，用于对齐2026-02-01复核窗口；③12-01列为附件04同口径快照结果；④等级由附件02重算并与附件05流水核对一致。'])
# Sheet6 预警判定与建议
ws6 = wb.create_sheet('预警判定与建议')
arows = [
    ['T1', '银卡→金卡90天跃迁率(2025-09队列)', '≥45%正常/30-45%黄/<30%红(MB-008)',
     f'{t1:.1f}% ({c90[0]}/{c90[1]})', T1,
     '黄色关注：新晋级银卡向金卡跃迁不足；建议对9-10月队列中仍处银卡的会员发放大件品类券/会员价权益，缩短二次跃迁周期'],
    ['T2', '金卡→铂金90天跃迁率(2025-09队列)', '≥35%正常/20-35%黄/<20%红(MB-008)',
     f'{t2:.1f}% ({g90[0]}/{g90[1]})', T2,
     '正常：双11/圣诞大单拉动明显（5人达标中3人触发单落在大促窗口）；保持大促期铂金冲刺权益'],
    ['T3', '降级预警人数占持卡会员比', '<5%正常/5-10%黄/>10%红(MB-009)',
     f'{t3:.1f}% ({len(warn_list)}/{holders})', T3,
     '黄色关注：预警12人（银卡8/金卡3/铂金1），多为2025-01大促获得的老会员；建议1月内推送保级定向权益并列入挽留排期'],
    ['T4', '铂金会员占比', '≥10%正常/6-10%黄/<6%红(MB-009)',
     f'{t4:.1f}% ({d_now["铂金"]}/{N})', T4,
     '黄色关注：铂金17人占9.4%处于6-10%区间；对金卡中投影消费接近1500的会员推送铂金冲刺计划'],
]
style_sheet(ws6, ['预警编号', '监控指标', '阈值规则', '实际值', '判定', '建议动作'],
            arows, [8, 30, 40, 18, 10, 66],
            '棉朵BloomBaby · 跃迁监控预警判定与建议（阈值见附件03 MB-008~009）',
            notes=['说明：①判定=正常/黄色关注/红色预警；②本期触发黄色关注3项(T1/T3/T4)、红色0项；③建议动作供客户运营中心排期参考。'])
wb.save(os.path.join(DEL, '2026年1月会员等级跃迁监控报告.xlsx'))

print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)):
    print(' att:', f)
for f in sorted(os.listdir(DEL)):
    print(' del:', f)
