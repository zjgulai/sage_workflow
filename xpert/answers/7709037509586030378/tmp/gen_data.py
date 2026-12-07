#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037509586030378 识别客户生命周期阶段（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby客户运营中心CRM专员，基准日2025-12-01（双11/黑五收官后、圣诞礼品季前），
# 对80名客户观察池执行流失预警阶段识别：RFM（WR-02）→ 月度快照衰退斜率（WR-04）→
# 行为信号分（WR-05）→ 预警总分与六档分层（WR-06）→ 挽回窗口映射（WR-07）→ 优先挽回名单（WR-08），
# 输出《2025年12月客户流失预警分层报告》。数据合成，全部数字可由附件按WR-01~08复算。
import json, os, sys, random, datetime as dt
from collections import OrderedDict, Counter
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

random.seed(20251201)
BASE = dt.date(2025, 12, 1)          # 基准日
W12 = BASE - dt.timedelta(days=365)  # 近12个月起点 2024-12-01
SIG_START = dt.date(2025, 11, 1)     # 行为信号窗口（登录/浏览/加购等）近30天
SIG_END = dt.date(2025, 11, 30)
RFD_START = BASE - dt.timedelta(days=90)   # 退款/投诉窗口 2025-09-02
SNAP_MONTHS = [dt.date(2025, 8, 31), dt.date(2025, 9, 30),
               dt.date(2025, 10, 31), dt.date(2025, 11, 30)]
D = lambda y, m, d: dt.date(y, m, d)
RD = lambda a, b: D(*a) + dt.timedelta(days=random.randint(0, (D(*b) - D(*a)).days))

CHANNELS = ['Amazon US', '独立站', 'TikTok Shop', 'Amazon DE', '天猫国际',
            'Amazon UK', 'Mercado Libre', '京东国际']
SEGMENTS = ['孕妈人群', '宝宝0-1岁', '宝宝1-3岁', '宝宝3-6岁']
LEVELS = ['普通会员', '银卡会员', '金卡会员', '铂金会员']
CATS = {'纸尿裤拉拉裤': (28, 90), '湿巾棉柔巾': (12, 45), '奶粉辅食': (40, 130),
        '婴儿车安全座椅': (160, 420), '童装寝居': (25, 95),
        '洗护喂养': (18, 70), '玩具早教': (20, 85)}

# ============ 客户主数据（附件01，82名，含2名已注销） ============
# 原型：healthy活跃/observer观察/light轻预警候选/mid中预警候选/high高危/churned已流失/closing已注销
ARCH = (['healthy'] * 28 + ['observer'] * 10 + ['light'] * 10 + ['mid'] * 10 +
        ['high'] * 12 + ['churned'] * 10 + ['closing'] * 2)
customers = []
for i, arch in enumerate(ARCH, 1):
    cid = 'CU-%03d' % i
    lv = {'healthy': random.choices(LEVELS, [2, 8, 10, 8])[0],
          'observer': random.choices(LEVELS, [3, 6, 6, 3])[0],
          'light': random.choices(LEVELS, [4, 7, 5, 2])[0],
          'mid': random.choices(LEVELS, [4, 7, 4, 2])[0],
          'high': random.choices(LEVELS, [4, 6, 5, 2])[0],
          'churned': random.choices(LEVELS, [5, 7, 4, 1])[0],
          'closing': random.choices(LEVELS, [8, 4, 1, 0])[0]}[arch]
    customers.append(dict(
        cid=cid, arch=arch,
        channel=random.choice(CHANNELS),
        level=lv, seg=random.choice(SEGMENTS),
        reg=RD((2024, 1, 1), (2024, 11, 30)) if arch != 'closing' else RD((2023, 6, 1), (2024, 6, 30)),
        status='已注销' if arch == 'closing' else '正常'))
assert len(customers) == 82

# ============ 订单明细（附件02数据源） ============
def order_span(arch):
    """返回 [(order_date_range), n_orders] 计划：last 区间控制 R 天数"""
    if arch == 'healthy':   # 活跃：全年多单，末单11月内 R≤26
        return random.randint(5, 9), [(2025, 2, 1), (2025, 11, 5)], [(2025, 11, 6), (2025, 11, 30)]
    if arch == 'observer':  # 末单10-10~11-20 → R 11~52
        return random.randint(3, 6), [(2025, 3, 1), (2025, 10, 5)], [(2025, 10, 10), (2025, 11, 20)]
    if arch == 'light':     # 末单09-25~10-20 → R 42~67
        return random.randint(3, 5), [(2025, 4, 1), (2025, 9, 15)], [(2025, 9, 25), (2025, 10, 20)]
    if arch == 'mid':       # 末单08-20~09-20 → R 72~103
        return random.randint(3, 6), [(2025, 2, 1), (2025, 8, 15)], [(2025, 8, 20), (2025, 9, 20)]
    if arch == 'high':      # 末单06-05~08-20 → R 103~179
        return random.randint(3, 6), [(2024, 12, 5), (2025, 5, 30)], [(2025, 6, 5), (2025, 8, 20)]
    if arch == 'churned':   # 末单≤06-03 → R>180
        return random.randint(2, 6), [(2024, 12, 5), (2025, 4, 30)], [(2025, 5, 1), (2025, 6, 3)]
    if arch == 'closing':   # 已注销：历史订单，不入池
        return random.randint(2, 4), [(2025, 3, 1), (2025, 8, 31)], [(2025, 8, 20), (2025, 9, 15)]

orders = []   # (cid, date, cat, amount, status)
REFUND_FLAG = {}   # cid -> True（近90天有退款订单）
# 指定若干客户在近90天窗口（09-02~11-30）内有一笔已退款订单（不计入RFM，仅作行为信号）
refund_cids = set(random.sample([c['cid'] for c in customers if c['arch'] == 'mid'], 4) +
                  random.sample([c['cid'] for c in customers if c['arch'] == 'high'], 5) +
                  random.sample([c['cid'] for c in customers if c['arch'] == 'light'], 2) +
                  random.sample([c['cid'] for c in customers if c['arch'] == 'observer'], 1))

for c in customers:
    n, span_main, span_last = order_span(c['arch'])
    dates = sorted([RD(span_main[0], span_main[1]) for _ in range(n - 1)] +
                   [RD(span_last[0], span_last[1])])
    for dte in dates:
        cat = random.choice(list(CATS))
        lo, hi = CATS[cat]
        amt = round(random.uniform(lo, hi), 2)
        orders.append([c['cid'], dte, cat, amt, '已完成'])
    if c['cid'] in refund_cids:
        cat = random.choice(list(CATS)); lo, hi = CATS[cat]
        rdate = RD((2025, 9, 5), (2025, 11, 28))
        orders.append([c['cid'], rdate, cat, round(random.uniform(lo, hi), 2), '已退款'])
        REFUND_FLAG[c['cid']] = True

orders.sort(key=lambda o: o[1])
for i, o in enumerate(orders, 1):
    o.insert(0, 'SO-%04d' % i)   # 订单号按日期序
orders_cols = ['订单ID', '客户ID', '下单日期', '渠道站点', '品类', '金额USD', '订单状态']
site_of = {c['cid']: c['channel'] for c in customers}
orders_full = [[o[0], o[1], o[2].isoformat(), site_of[o[1]], o[3], o[4], o[5]] for o in orders]

# ============ RFM 计算（WR-02/03/04） ============
def rfm_at(cid, asof):
    """已完成口径：R天数/F订单数/M金额USD；无订单→None"""
    done = [o for o in orders if o[1] == cid and o[5] == '已完成' and o[2] > asof - dt.timedelta(days=365) and o[2] <= asof]
    if not done:
        return None
    r = (asof - max(o[2] for o in done)).days
    f = len(done)
    m = round(sum(o[4] for o in done), 2)
    return r, f, m

def r_bucket(r): return 5 if r <= 15 else 4 if r <= 30 else 3 if r <= 60 else 2 if r <= 90 else 1
def f_bucket(f): return 5 if f >= 8 else 4 if f >= 6 else 3 if f >= 4 else 2 if f >= 2 else 1
def m_bucket(m): return 5 if m >= 800 else 4 if m >= 500 else 3 if m >= 300 else 2 if m >= 100 else 1

snapshots = {}   # cid -> {month: (r,f,m,rb,fb,mb,comp) or None}
for c in customers:
    snapshots[c['cid']] = {}
    for me in SNAP_MONTHS:
        v = rfm_at(c['cid'], me)
        snapshots[c['cid']][me] = (v + (r_bucket(v[0]), f_bucket(v[1]), m_bucket(v[2]),
                                        r_bucket(v[0]) + f_bucket(v[1]) + m_bucket(v[2]))) if v else None

# ============ 行为信号（附件04数据源，WR-05） ============
# 各原型信号生成概率；(login, views, cart, coupon, engage, unsub, ticket, intent)
def gen_signal(arch):
    p = {
        'healthy':  dict(login=(6, 15), views=(8, 30), cart=.50, coupon=.40, engage=.30, unsub=0, ticket=0, intent=0),
        'observer': dict(login=(2, 6), views=(3, 12), cart=.30, coupon=.20, engage=.15, unsub=.10, ticket=.05, intent=.05),
        'light':    dict(login=(0, 3), views=(0, 6), cart=.20, coupon=.15, engage=.05, unsub=.25, ticket=.15, intent=.10),
        'mid':      dict(login=(0, 2), views=(0, 4), cart=.10, coupon=.05, engage=0, unsub=.40, ticket=.30, intent=.20),
        'high':     dict(login=(0, 1), views=(0, 3), cart=.05, coupon=0, engage=0, unsub=.60, ticket=.35, intent=.35),
        'churned':  dict(login=(0, 1), views=(0, 2), cart=0, coupon=0, engage=0, unsub=.40, ticket=.10, intent=.15),
        'closing':  dict(login=(0, 1), views=(0, 2), cart=0, coupon=0, engage=0, unsub=.30, ticket=.10, intent=.10)}[arch]
    return dict(
        login=random.randint(*p['login']), views=random.randint(*p['views']),
        cart=1 if random.random() < p['cart'] else 0,
        coupon=1 if random.random() < p['coupon'] else 0,
        engage=1 if random.random() < p['engage'] else 0,
        unsub=1 if random.random() < p['unsub'] else 0,
        ticket=random.choices([0, 1, 2], [100 - int(p['ticket'] * 100), int(p['ticket'] * 90), int(p['ticket'] * 10)])[0],
        intent=1 if random.random() < p['intent'] else 0)

signals = {c['cid']: gen_signal(c['arch']) for c in customers}
for cid in REFUND_FLAG:
    signals[cid]['refund'] = 1

def behavior_score(s):
    sc = 0
    sc += 2 if s['cart'] else 0
    sc += 1 if s['coupon'] else 0
    sc += 1 if s['views'] >= 5 else 0
    sc += 1 if s['engage'] else 0
    sc += -2 if s['login'] == 0 else 0
    sc += -4 if s['unsub'] else 0
    sc += -3 if s.get('refund') else 0
    sc += -3 * s['ticket']
    sc += -1 if s['intent'] else 0
    return sc

# ============ 预警分层流水线（WR-05/06/07/08） ============
TIER_ORDER = ['健康', '观察', '轻度预警', '中度预警', '高危预警', '已流失']
def r_tier(r): return 0 if r <= 30 else 1 if r <= 60 else 2 if r <= 90 else 3 if r <= 120 else 4
def slope_tier(sl): return 0 if sl is None or sl >= 0 else 1 if sl >= -3 else 2
def behav_tier(b): return 0 if b >= -1 else 1 if b >= -4 else 2

WINDOW = {
 '健康': ('—', '常规维护：月度会员内容+常规券', '会员运营（例行）'),
 '观察': ('30天自然窗口', '品类内容触达+签到/互动引导', 'CRM专员'),
 '轻度预警': ('21天黄金窗口', '专属品类券+断购品类提醒+企微内容触达', 'CRM专员+社群运营'),
 '中度预警': ('30天关键窗口', '高价值券包+企微1v1回访+客服关怀', 'CRM主管+客服主管'),
 '高危预警': ('14天最后窗口', '大额召回券+外呼/短信强触达；窗口内未响应转公海', '客户运营经理+客服外呼'),
 '已流失': ('90天重激活窗口', '大促节点召回活动（圣诞/年货节）+公海池再营销', '增长运营'),
}
KPI = [
 ('K1 高危+已流失占比', '<20%正常 / 20~30%关注 / ≥30%红色'),
 ('K2 中预警及以上占比', '<15%正常 / 15~25%关注 / ≥25%红色'),
 ('K3 优先挽回名单', '价值高（M≥$500或F≥5）且分层∈{轻/中/高危}客户100%入单，含动作/责任/时限'),
]

pool = [c for c in customers if c['status'] == '正常']
assert len(pool) == 80
results = OrderedDict()
for c in pool:
    cid = c['cid']
    cur = rfm_at(cid, BASE - dt.timedelta(days=1))  # 截至11-30
    r, f, m = cur
    comp_nov = snapshots[cid][dt.date(2025, 11, 30)][6]
    comp_aug = snapshots[cid][dt.date(2025, 8, 31)]
    slope = None if comp_aug is None else comp_nov - comp_aug[6]
    bsc = behavior_score(signals[cid])
    rt = 'EX' if r > 180 else r_tier(r)
    st = slope_tier(slope)
    bt = behav_tier(bsc)
    total = 4 if rt == 'EX' else rt + st + bt
    if rt == 'EX' or r > 180:
        tier = '已流失'
    elif total == 0:
        tier = '健康'
    elif total <= 2:
        tier = '观察'
    elif total <= 4:
        tier = '轻度预警'
    elif total <= 6:
        tier = '中度预警'
    else:
        tier = '高危预警'
    value_hi = (m >= 500 or f >= 5)
    win, act, role = WINDOW[tier]
    prio = tier in ('轻度预警', '中度预警', '高危预警') and value_hi
    prank = {'高危预警': 0, '中度预警': 1, '轻度预警': 2}[tier] if prio else 9
    results[cid] = dict(cid=cid, ch=c['channel'], lv=c['level'], seg=c['seg'],
                        r=r, f=f, m=m, comp_nov=comp_nov,
                        comp_aug=None if comp_aug is None else comp_aug[6],
                        slope=slope, slope_t=st, bsc=bsc, bsc_t=bt,
                        r_t=rt, total=total, tier=tier, win=win, act=act, role=role,
                        value_hi=value_hi, prio=prio, prank=prank)

tier_dist = Counter(v['tier'] for v in results.values())
plist = sorted([v for v in results.values() if v['prio']],
               key=lambda v: (v['prank'], -v['m']))
k1 = tier_dist['高危预警'] + tier_dist['已流失']
k1v = round(k1 / 80 * 100, 1)
k2 = k1 + tier_dist['中度预警']
k2v = round(k2 / 80 * 100, 1)
k1s = '正常' if k1v < 20 else '关注' if k1v < 30 else '红色预警'
k2s = '正常' if k2v < 15 else '关注' if k2v < 25 else '红色预警'

print('pool', len(pool), '| orders', len(orders_full),
      '| 已完成', sum(1 for o in orders_full if o[6] == '已完成'),
      '| 已退款', sum(1 for o in orders_full if o[6] == '已退款'))
print('分层分布:', dict(tier_dist), '| K1=%.1f%%(%s) K2=%.1f%%(%s)' % (k1v, k1s, k2v, k2s))
print('优先挽回名单:', len(plist), [v['cid'] for v in plist])
for v in results.values():
    print(v['cid'], v['tier'], 'R=%d F=%d M=%.0f' % (v['r'], v['f'], v['m']),
          'aug=%s nov=%s slope=%s(%d) bsc=%d(%d) rt=%s tot=%s val=%s' % (
              v['comp_aug'], v['comp_nov'], v['slope'], v['slope_t'],
              v['bsc'], v['bsc_t'], v['r_t'], v['total'], '高' if v['value_hi'] else '一般'))

# ============ 附件01 客户主数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户主数据'
write_title(ws, '棉朵BloomBaby · 附件01 客户主数据（CRM导出，口径2025-12-01）', 7)
ws.append([])
hdr = ['客户ID', '注册渠道', '会员等级', '母婴人群标签', '注册日期', '主营站点', '账号状态']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in customers:
    ws.append([c['cid'], c['channel'], c['level'], c['seg'],
               c['reg'].isoformat(), c['channel'], c['status']])
autowidth(ws, [10, 16, 12, 14, 12, 16, 10]); wrap_all(ws, ws.max_row - 82 + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('观察池口径', 'WR-01：观察池=账号状态=正常 且 近12个月（2024-12-01~2025-11-30）有≥1笔"已完成"订单的客户；账号状态=已注销的客户（CU-081、CU-082）剔除，不进入预警分层'),
 ('会员等级', '普通会员/银卡会员/金卡会员/铂金会员，CRM现行四级体系'),
 ('母婴人群标签', '按宝宝所处阶段标注：孕妈人群/宝宝0-1岁/宝宝1-3岁/宝宝3-6岁，用于分层交叉分析'),
 ('注册渠道', '客户首次注册的触达渠道；主营站点为当前主要下单站点'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_客户主数据.xlsx')); print('att01 done')

# ============ 附件02 客户订单明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单明细'
write_title(ws, '棉朵BloomBaby · 附件02 客户订单明细（2024-12-01~2025-11-30，USD口径）', 7)
ws.append([])
ws.append(orders_cols); style_header(ws, ws.max_row, len(orders_cols))
for row in orders_full:
    ws.append(row)
autowidth(ws, [10, 10, 12, 16, 16, 10, 10]); wrap_all(ws, ws.max_row - len(orders_full) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('订单范围', '近12个月（2024-12-01~2025-11-30）全部订单记录，含"已完成"与"已退款"两种状态；订单金额USD口径'),
 ('已完成口径', 'WR-02：仅订单状态=已完成的订单计入R/F/M；已退款订单不计入R/F/M，但下单日期落在近90天（2025-09-02~2025-11-30）内的已退款订单作为行为信号"近90天退款"计入WR-05'),
 ('复算路径', 'R=基准日2025-12-01-该客户最近已完成下单日；F=近12个月已完成订单数；M=近12个月已完成订单金额合计'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_客户订单明细.xlsx')); print('att02 done')

# ============ 附件03 RFM月度快照 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'RFM月度快照'
write_title(ws, '棉朵BloomBaby · 附件03 RFM月度快照（2025-08/09/10/11四月末，CRM系统按WR-03口径生成）', 9)
ws.append([])
hdr = ['客户ID', '快照月末', 'R天数', 'F订单数', 'M金额USD', 'R分', 'F分', 'M分', '综合分']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in pool:
    for me in SNAP_MONTHS:
        v = snapshots[c['cid']][me]
        if v is None:
            ws.append([c['cid'], me.isoformat(), '—', '—', '—', '—', '—', '—', '—（尚无订单）'])
        else:
            ws.append([c['cid'], me.isoformat(), v[0], v[1], v[2], v[3], v[4], v[5], v[6]])
autowidth(ws, [10, 12, 8, 8, 12, 6, 6, 6, 12])
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('快照口径', '每月末以该日为观察点，按WR-02/03同一口径计算R/F/M并分档，综合分=R分+F分+M分（3~15）；快照仅含观察池80名客户'),
 ('尚无订单', '该月末前近12个月无已完成订单→记"—"；WR-04衰退斜率计算中8月末综合分="—"的客户按平稳档0处理'),
 ('衰退斜率', 'WR-04：衰退斜率=综合分(2025-11-30)-综合分(2025-08-31)；分档：≥0→0档(平稳/上升)，-3~-1→1档(轻度衰退)，≤-4→2档(显著衰退)'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_RFM月度快照.xlsx')); print('att03 done')

# ============ 附件04 行为信号明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '行为信号明细'
write_title(ws, '棉朵BloomBaby · 附件04 行为信号明细（近30天=2025-11-01~11-30；退款/投诉=近90天=2025-09-02~11-30）', 11)
ws.append([])
hdr = ['客户ID', '近30天登录次数', '近30天浏览次数', '加购未付款(0/1)', '领券未核销(0/1)',
       '会员互动(0/1)', '退订营销消息(0/1)', '客服流失意向(0/1)',
       '近90天投诉工单数', '近90天退款(0/1)', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in pool:
    s = signals[c['cid']]
    ws.append([c['cid'], s['login'], s['views'], s['cart'], s['coupon'], s['engage'],
               s['unsub'], s['intent'], s['ticket'], s.get('refund', 0),
               '退款订单见附件02' if s.get('refund') else ''])
autowidth(ws, [10, 12, 12, 13, 13, 11, 15, 15, 15, 13, 18]); wrap_all(ws, ws.max_row - 80 + 1)
ws2 = wb.create_sheet('计分口径')
ws2.append(['信号项', '分值', '窗口/说明']); style_header(ws2, 1, 3)
for a, b, cc in [
 ('加购未付款', '+2', '近30天购物车有未付款商品（挽回抓手）'),
 ('领券未核销', '+1', '近30天领取优惠券未核销'),
 ('近30天浏览次数≥5', '+1', '商品详情页浏览行为'),
 ('会员互动', '+1', '近30天签到/问卷/评价任一'),
 ('近30天登录次数=0', '-2', 'App/站点无任何登录'),
 ('退订营销消息', '-4', '近30天退订短信/邮件/push任一'),
 ('近90天退款', '-3', '与附件02已退款订单一致可复核'),
 ('近90天投诉工单数', '-3/单', '客服系统工单，按单数累计扣分'),
 ('客服流失意向', '-1', '客服会话中表达比价/转竞品/停用意向'),
 ('行为分合计', 'Σ(-13~+5)', 'WR-05：≥-1→0档，-4~-2→1档，≤-5→2档'),
]:
    ws2.append([a, b, cc])
autowidth(ws2, [24, 12, 70]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_行为信号明细.xlsx')); print('att04 done')

# ============ 附件05 流失预警规则与挽回策略 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '预警规则WR-01~08'
write_title(ws, '棉朵BloomBaby · 附件05 客户流失预警规则与挽回策略（WR-01~08，2025-12-01版）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['WR-01', '观察池与基准日', '观察池=附件01中账号状态=正常 且 近12个月（2024-12-01~2025-11-30）有≥1笔"已完成"订单的客户；账号状态=已注销/测试剔除。基准日=2025-12-01', '观察池80名客户进入预警分层'],
 ['WR-02', 'RFM指标计算', '仅"已完成"订单计入：R=基准日-该客户最近已完成下单日（天数）；F=近12个月已完成订单数；M=近12个月已完成订单金额合计（USD）。已退款/已取消订单不计入R/F/M', '客户级R/F/M明细'],
 ['WR-03', 'RFM分档与综合分', 'R分：R≤15→5；16~30→4；31~60→3；61~90→2；>90→1。F分：F≥8→5；6~7→4；4~5→3；2~3→2；1→1。M分：M≥$800→5；$500~799→4；$300~499→3；$100~299→2；<$100→1。综合分=R分+F分+M分（3~15）；月度快照见附件03', '当前综合分+月度快照'],
 ['WR-04', '衰退斜率', '衰退斜率=综合分(2025-11-30)-综合分(2025-08-31)；8月末综合分="—"（尚无订单）的客户斜率记"—"按0档处理。分档：斜率≥0→0档（平稳/上升）；-3~-1→1档（轻度衰退）；≤-4→2档（显著衰退）', '斜率档0/1/2'],
 ['WR-05', '行为信号分', '按附件04信号表计分：积极=加购未付款+2、领券未核销+1、近30天浏览≥5次+1、会员互动+1；消极=近30天0登录-2、退订营销消息-4、近90天退款-3、投诉工单-3/单、客服流失意向-1。行为分=Σ；分档：≥-1→0档；-4~-2→1档；≤-5→2档', '行为档0/1/2'],
 ['WR-06', '预警分层', 'R档：R≤30→0；31~60→1；61~90→2；91~120→3；121~180→4；R>180→直接判"已流失"（不进预警总分）。预警总分=R档+斜率档+行为档（0~8）：总分0→健康；1~2→观察；3~4→轻度预警；5~6→中度预警；≥7→高危预警', '六档分层：健康/观察/轻度预警/中度预警/高危预警/已流失'],
 ['WR-07', '挽回窗口映射', '健康→常规维护；观察→30天自然窗口；轻度预警→21天黄金窗口；中度预警→30天关键窗口；高危预警→14天最后窗口（窗口内未响应转公海）；已流失→90天重激活窗口（大促节点召回）。动作/责任见"挽回窗口映射"表', '分层→窗口/动作/责任'],
 ['WR-08', '优先挽回名单与监控指标', '客户价值=高（M≥$500或F≥5）；优先挽回名单=价值高 且 分层∈{轻度/中度/高危预警}，排序：高危>中>轻，同层内M降序。监控指标：K1 高危+已流失占比<20%正常/20~30%关注/≥30%红色；K2 中预警及以上占比<15%正常/15~25%关注/≥25%红色；K3 名单覆盖率100%', '输出名单+KPI判定'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [9, 18, 105, 42]); wrap_all(ws, ws.max_row - len(rules) + 1)
ws2 = wb.create_sheet('挽回窗口映射')
ws2.append(['分层', '挽回窗口', '核心动作', '责任角色', '触发条件']); style_header(ws2, 1, 5)
for t in TIER_ORDER:
    w, a, r_ = WINDOW[t]
    ws2.append([t, w, a, r_, 'WR-06分层=' + t])
autowidth(ws2, [12, 18, 60, 26, 20]); wrap_all(ws2, 2)
ws3 = wb.create_sheet('监控指标KPI')
ws3.append(['指标', '阈值', '说明']); style_header(ws3, 1, 3)
for a, b in KPI:
    ws3.append([a, b, '占比分母=观察池80名'])
autowidth(ws3, [22, 50, 40]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件05_流失预警规则与挽回策略.xlsx')); print('att05 done')

# ============ deliverable《2025年12月客户流失预警分层报告.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '分层判定明细'
write_title(ws, '棉朵BloomBaby · 2025年12月客户流失预警分层报告 · 分层判定明细（观察池80名，基准日2025-12-01）', 10)
ws.append([])
hdr = ['客户ID', '注册渠道', '会员等级', '母婴人群', 'R天数', 'F订单数', 'M金额USD',
       '综合分(11月末)', '综合分(8月末)', '衰退斜率', '斜率档', '行为分', '行为档',
       'R档', '预警总分', '分层', '挽回窗口', '客户价值', '优先挽回', '建议动作']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for cid, v in results.items():
    ws.append([cid, v['ch'], v['lv'], v['seg'], v['r'], v['f'], v['m'], v['comp_nov'],
               '—' if v['comp_aug'] is None else v['comp_aug'],
               '—' if v['slope'] is None else v['slope'], v['slope_t'],
               v['bsc'], v['bsc_t'], 'EX(>180)' if v['r'] > 180 else v['r_t'],
               '—' if v['tier'] == '已流失' else v['total'], v['tier'], v['win'],
               '高' if v['value_hi'] else '一般', '是' if v['prio'] else '—', v['act']])
autowidth(ws, [9, 14, 10, 11, 7, 8, 10, 12, 12, 9, 7, 7, 7, 9, 9, 10, 16, 8, 9, 46])
wrap_all(ws, ws.max_row - 80 + 1)

ws2 = wb.create_sheet('分层分布与交叉')
write_title(ws2, '棉朵BloomBaby · 预警分层报告 · 分层分布与人群/渠道交叉（分母=观察池80）', 8)
ws2.append([])
ws2.append(['分层', '客户数', '占比', '平均M(USD)', '高价值客户数', '挽回窗口', '核心动作', '责任角色'])
style_header(ws2, ws2.max_row, 8)
for t in TIER_ORDER:
    vs = [v for v in results.values() if v['tier'] == t]
    w, a, r_ = WINDOW[t]
    ws2.append([t, len(vs), pct(len(vs), 80),
                round(sum(v['m'] for v in vs) / len(vs), 2) if vs else '—',
                sum(1 for v in vs if v['value_hi']), w, a, r_])
ws2.append(['合计', 80, '100.0%', round(sum(v['m'] for v in results.values()) / 80, 2),
            sum(1 for v in results.values() if v['value_hi']), '—', '—', '—'])
ws2.append([])
ws2.append(['母婴人群×分层交叉', '健康', '观察', '轻度预警', '中度预警', '高危预警', '已流失', '合计'])
style_header(ws2, ws2.max_row, 8)
for sg in SEGMENTS:
    row = [sg] + [sum(1 for v in results.values() if v['seg'] == sg and v['tier'] == t) for t in TIER_ORDER]
    ws2.append(row + [sum(1 for v in results.values() if v['seg'] == sg)])
ws2.append([])
ws2.append(['监控指标', '数值', '阈值', '判定', '', '', '', ''])
style_header(ws2, ws2.max_row, 8)
ws2.append(['K1 高危+已流失占比', f'{k1}/80={k1v}%', '<20%正常/20~30%关注/≥30%红色', k1s])
ws2.append(['K2 中预警及以上占比', f'{k2}/80={k2v}%', '<15%正常/15~25%关注/≥25%红色', k2s])
ws2.append(['K3 优先挽回名单覆盖', f'{len(plist)}名入单', '价值高×预警客户100%入单', '达成' if plist else '关注'])
autowidth(ws2, [16, 10, 12, 14, 14, 18, 44, 24]); wrap_all(ws2, 3)

ws3 = wb.create_sheet('优先挽回名单')
write_title(ws3, '棉朵BloomBaby · 预警分层报告 · 优先挽回名单（价值高= M≥$500或F≥5 且 分层∈轻/中/高危；高危>中>轻，同层M降序）', 10)
ws3.append([])
hdr3 = ['优先级', '客户ID', '分层', '会员等级', '母婴人群', 'R天数', 'M金额USD',
        '衰退斜率', '行为分', '挽回窗口', '挽回动作', '责任角色']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for i, v in enumerate(plist, 1):
    ws3.append(['P%d' % i, v['cid'], v['tier'], v['lv'], v['seg'], v['r'], v['m'],
                '—' if v['slope'] is None else v['slope'], v['bsc'], v['win'], v['act'], v['role']])
ws3.append([])
ws3.append(['统计', f'名单{len(plist)}名：高危{sum(1 for v in plist if v["tier"]=="高危预警")}/中预警{sum(1 for v in plist if v["tier"]=="中度预警")}/轻预警{sum(1 for v in plist if v["tier"]=="轻度预警")}',
            '', '', '', '', '', '', '', '', 'WR-08'])
autowidth(ws3, [8, 9, 11, 11, 12, 7, 11, 9, 7, 16, 46, 24]); wrap_all(ws3, 3)

ws4 = wb.create_sheet('挽回窗口与策略映射')
write_title(ws4, '棉朵BloomBaby · 预警分层报告 · 挽回窗口与策略映射（WR-07）', 6)
ws4.append([])
hdr4 = ['分层', '客户数', '占比', '挽回窗口', '核心动作', '责任角色']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
for t in TIER_ORDER:
    n = tier_dist.get(t, 0); w, a, r_ = WINDOW[t]
    ws4.append([t, n, pct(n, 80), w, a, r_])
autowidth(ws4, [12, 8, 12, 18, 60, 26]); wrap_all(ws4, 3)

ws5 = wb.create_sheet('口径说明')
write_title(ws5, '棉朵BloomBaby · 预警分层报告 · 口径说明', 2)
ws5.append([])
ws5.append(['说明项', '内容']); style_header(ws5, 1, 2)
for a, b in [
 ('基准日与观察池', '基准日2025-12-01；观察池=账号状态正常且近12个月有≥1笔已完成订单，共80名（剔除已注销CU-081/CU-082）'),
 ('RFM口径', '仅已完成订单计入R/F/M（WR-02）；已退款订单不计入RFM，但近90天已退款计入行为信号'),
 ('衰退斜率', '斜率=综合分(11月末)-综合分(8月末)，附件03快照复算；8月末"—"按0档'),
 ('行为分', '附件04信号表按WR-05加总（-13~+5）；退款信号可与附件02已退款订单交叉核对'),
 ('分层口径', 'R>180→已流失（直接判定）；否则预警总分=R档(0~4)+斜率档(0~2)+行为档(0~2)，0健康/1~2观察/3~4轻预警/5~6中预警/≥7高危'),
 ('挽回窗口', '健康常规维护/观察30天/轻预警21天黄金/中预警30天关键/高危14天最后/已流失90天重激活'),
 ('优先挽回名单', '价值高(M≥$500或F≥5)且分层∈{轻/中/高危}，排序高危>中>轻、同层M降序'),
 ('占比分母', '所有占比分母=观察池80名；监控指标K1/K2阈值见WR-08'),
 ('数据来源', '附件01~05，规则WR-01~08；全部数字可独立复算'),
]:
    ws5.append([a, b])
autowidth(ws5, [16, 110]); wrap_all(ws5, 2)
wb.save(os.path.join(DEL, '2025年12月客户流失预警分层报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    pool_n=len(pool), master_n=len(customers), closed_n=len(customers) - len(pool),
    orders_n=len(orders_full),
    done_n=sum(1 for o in orders_full if o[6] == '已完成'),
    refund_n=sum(1 for o in orders_full if o[6] == '已退款'),
    refund_cids=sorted(REFUND_FLAG),
    tier_dist={t: tier_dist.get(t, 0) for t in TIER_ORDER},
    k1_n=k1, k1_pct=k1v, k1_status=k1s,
    k2_n=k2, k2_pct=k2v, k2_status=k2s,
    plist=[dict(rank='P%d' % i, cid=v['cid'], tier=v['tier'], m=v['m'], r=v['r'])
           for i, v in enumerate(plist, 1)],
    plist_n=len(plist),
    value_hi_n=sum(1 for v in results.values() if v['value_hi']),
    slope_null=[v['cid'] for v in results.values() if v['slope'] is None],
    customers={cid: dict(tier=v['tier'], r=v['r'], f=v['f'], m=v['m'],
                         comp_aug=v['comp_aug'], comp_nov=v['comp_nov'],
                         slope=v['slope'], bsc=v['bsc'], total=v['total'],
                         prio=v['prio'], value_hi=v['value_hi'])
               for cid, v in results.items()},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
