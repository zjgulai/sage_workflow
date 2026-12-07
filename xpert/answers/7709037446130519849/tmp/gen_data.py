#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037446130519849 监控客户阶段转化（P1 meta_hit=true）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby客户运营中心，双11大促新客（2025-11-01~11-11首触，60人）AIPL转化漏斗周监控
#   监控周：W1=截至2025-11-16 / W2=11-23 / W3=11-30 / W4=12-07（每周日24:00快照，累计口径）
#   AIPL阶段：认知A<兴趣I<购买P<忠诚L（L=累计支付订单≥2），判定取已达最高阶段、只升不降
#   基线：附件04=CDP导出的W1快照；附件05=618新客队列同期转化基准（85人）
# 自包含：全部参数内联；样式助手复用 tmp/package_template/xlsx_common.py
#
# 关键可复算口径（由本脚本从 CUST 计划表实际计算，写入 stats.json）：
#   周度分布 A/I/P/L：W1=21/22/15/2，W2=11/21/20/8，W3=10/17/20/13，W4=10/15/22/13
#   W4漏斗：兴趣渗透(≥I)=50/60=83.3%，购买转化(≥P)=35/60=58.3%，忠诚占比=13/60=21.7%
#          购买→忠诚=13/35=37.1%，认知滞留=10/60=16.7%
#   预警：T1=58.3%≥55%正常 / T2=16.7%∈15~25%黄色 / T3=37.1%∈30~40%黄色 / T4=|58.3-62.4|=4.1pp≤5pp正常
import json, os, sys, random
from collections import OrderedDict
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

N = 60
WEEKS = OrderedDict([
    ('W1', '2025-11-16'),
    ('W2', '2025-11-23'),
    ('W3', '2025-11-30'),
    ('W4', '2025-12-07'),
])
STAGES = ['认知A', '兴趣I', '购买P', '忠诚L']

# ============ 客户计划表 ============
# (客户ID, 拉新渠道, 人群标签, 首触日期, 首个兴趣日或None, 首单日或None, 次单日或None)
# 首触=获客触点(广告点击/进店/直播观看)；兴趣行为=收藏/加购/领试用/详情深读/咨询客服
CUST = [
    # ---- 忠诚L（双订单）×13 ----
    ('CU-101', '天猫国际',   '孕晚期孕妈', '2025-11-03', '2025-11-08', '2025-11-11', '2025-11-15'),
    ('CU-102', '微信私域',   '0-6月宝妈',  '2025-11-01', '2025-11-05', '2025-11-11', '2025-11-16'),
    ('CU-103', '天猫国际',   '0-6月宝妈',  '2025-11-02', '2025-11-06', '2025-11-11', '2025-11-21'),
    ('CU-104', '抖音全球购', '孕晚期孕妈', '2025-11-04', '2025-11-09', '2025-11-11', '2025-11-22'),
    ('CU-105', '京东国际',   '1-3岁宝妈',  '2025-11-05', '2025-11-10', '2025-11-11', '2025-11-23'),
    ('CU-106', '微信私域',   '0-6月宝妈',  '2025-11-03', '2025-11-07', '2025-11-11', '2025-11-19'),
    ('CU-107', '天猫国际',   '7-12月宝妈', '2025-11-06', '2025-11-11', '2025-11-13', '2025-11-20'),
    ('CU-108', '拼多多国际', '0-6月宝妈',  '2025-11-08', None,         '2025-11-18', '2025-11-22'),
    ('CU-109', '京东国际',   '0-6月宝妈',  '2025-11-09', '2025-11-19', '2025-11-21', '2025-11-28'),
    ('CU-110', '抖音全球购', '孕晚期孕妈', '2025-11-05', '2025-11-10', '2025-11-12', '2025-11-27'),
    ('CU-111', '天猫国际',   '0-6月宝妈',  '2025-11-02', '2025-11-09', '2025-11-20', '2025-11-29'),
    ('CU-112', '微信私域',   '1-3岁宝妈',  '2025-11-04', '2025-11-08', '2025-11-18', '2025-11-28'),
    ('CU-113', '京东国际',   '孕晚期孕妈', '2025-11-07', '2025-11-18', '2025-11-26', '2025-11-30'),
    # ---- 购买P（单订单）×22 ----
    ('CU-114', '天猫国际',   '0-6月宝妈',  '2025-11-02', None,         '2025-11-11', None),
    ('CU-115', '抖音全球购', '孕晚期孕妈', '2025-11-05', None,         '2025-11-11', None),
    ('CU-116', '京东国际',   '1-3岁宝妈',  '2025-11-06', None,         '2025-11-11', None),
    ('CU-117', '微信私域',   '0-6月宝妈',  '2025-11-08', None,         '2025-11-12', None),
    ('CU-118', '小红书商城', '孕晚期孕妈', '2025-11-04', None,         '2025-11-11', None),
    ('CU-119', '天猫国际',   '7-12月宝妈', '2025-11-03', '2025-11-09', '2025-11-11', None),
    ('CU-120', '抖音全球购', '0-6月宝妈',  '2025-11-07', None,         '2025-11-14', None),
    ('CU-121', '微信私域',   '孕晚期孕妈', '2025-11-01', '2025-11-06', '2025-11-11', None),
    ('CU-122', '京东国际',   '0-6月宝妈',  '2025-11-09', None,         '2025-11-15', None),
    ('CU-123', '天猫国际',   '孕晚期孕妈', '2025-11-03', '2025-11-10', '2025-11-19', None),
    ('CU-124', '抖音全球购', '0-6月宝妈',  '2025-11-06', '2025-11-12', '2025-11-20', None),
    ('CU-125', '京东国际',   '孕晚期孕妈', '2025-11-08', '2025-11-13', '2025-11-21', None),
    ('CU-126', '拼多多国际', '1-3岁宝妈',  '2025-11-10', '2025-11-14', '2025-11-22', None),
    ('CU-127', '小红书商城', '0-6月宝妈',  '2025-11-07', '2025-11-15', '2025-11-23', None),
    ('CU-128', '天猫国际',   '0-6月宝妈',  '2025-11-11', '2025-11-18', '2025-11-22', None),
    ('CU-129', '抖音全球购', '7-12月宝妈', '2025-11-09', '2025-11-19', '2025-11-23', None),
    ('CU-130', '天猫国际',   '孕晚期孕妈', '2025-11-04', '2025-11-11', '2025-11-27', None),
    ('CU-131', '京东国际',   '0-6月宝妈',  '2025-11-06', '2025-11-13', '2025-11-28', None),
    ('CU-132', '抖音全球购', '孕晚期孕妈', '2025-11-10', '2025-11-20', '2025-11-28', None),
    ('CU-133', '拼多多国际', '0-6月宝妈',  '2025-11-11', '2025-11-22', '2025-11-29', None),
    ('CU-134', '小红书商城', '孕晚期孕妈', '2025-11-05', '2025-11-21', '2025-12-03', None),
    ('CU-135', '天猫国际',   '1-3岁宝妈',  '2025-11-08', '2025-11-26', '2025-12-05', None),
    # ---- 兴趣I（有兴趣行为、未购买）×15 ----
    ('CU-136', '天猫国际',   '0-6月宝妈',  '2025-11-03', '2025-11-12', None, None),
    ('CU-137', '天猫国际',   '孕晚期孕妈', '2025-11-05', '2025-11-14', None, None),
    ('CU-138', '天猫国际',   '7-12月宝妈', '2025-11-09', '2025-11-15', None, None),
    ('CU-139', '抖音全球购', '0-6月宝妈',  '2025-11-04', '2025-11-10', None, None),
    ('CU-140', '抖音全球购', '孕晚期孕妈', '2025-11-07', '2025-11-13', None, None),
    ('CU-141', '抖音全球购', '1-3岁宝妈',  '2025-11-10', '2025-11-16', None, None),
    ('CU-142', '抖音全球购', '0-6月宝妈',  '2025-11-08', '2025-11-12', None, None),
    ('CU-143', '京东国际',   '0-6月宝妈',  '2025-11-05', '2025-11-11', None, None),
    ('CU-144', '京东国际',   '孕晚期孕妈', '2025-11-09', '2025-11-14', None, None),
    ('CU-145', '小红书商城', '0-6月宝妈',  '2025-11-06', '2025-11-13', None, None),
    ('CU-146', '小红书商城', '1-3岁宝妈',  '2025-11-10', '2025-11-15', None, None),
    ('CU-147', '拼多多国际', '孕晚期孕妈', '2025-11-07', '2025-11-12', None, None),
    ('CU-148', '拼多多国际', '0-6月宝妈',  '2025-11-09', '2025-11-19', None, None),
    ('CU-149', '微信私域',   '0-6月宝妈',  '2025-11-06', '2025-11-11', None, None),
    ('CU-150', '微信私域',   '1-3岁宝妈',  '2025-11-08', '2025-11-20', None, None),
    # ---- 认知A（仅触点，无兴趣无购买）×10 ----
    ('CU-151', '天猫国际',   '0-6月宝妈',  '2025-11-04', None, None, None),
    ('CU-152', '抖音全球购', '1-3岁宝妈',  '2025-11-08', None, None, None),
    ('CU-153', '京东国际',   '0-6月宝妈',  '2025-11-10', None, None, None),
    ('CU-154', '小红书商城', '孕晚期孕妈', '2025-11-06', None, None, None),
    ('CU-155', '小红书商城', '0-6月宝妈',  '2025-11-11', None, None, None),
    ('CU-156', '小红书商城', '7-12月宝妈', '2025-11-09', None, None, None),
    ('CU-157', '拼多多国际', '0-6月宝妈',  '2025-11-05', None, None, None),
    ('CU-158', '拼多多国际', '1-3岁宝妈',  '2025-11-10', None, None, None),
    ('CU-159', '拼多多国际', '孕晚期孕妈', '2025-11-07', None, None, None),
    ('CU-160', '微信私域',   '0-6月宝妈',  '2025-11-11', None, None, None),
]
assert len(CUST) == N

# ============ 事件流物化 ============
rng = random.Random(20251111)
TOUCH_TYPE = {'抖音全球购': '直播间观看', '小红书商城': '笔记种草进店'}
I_TYPES = ['收藏商品', '加入购物车', '领取试用装', '详情页深读≥90秒', '咨询客服']
PRICE_BAND = {'孕晚期孕妈': (80, 220), '0-6月宝妈': (25, 120), '7-12月宝妈': (20, 90), '1-3岁宝妈': (15, 80)}

events = []          # (客户ID, 日期, 类型, 渠道, 金额USD或None, 订单号或None)
order_seq = 0
evt_seq = 0
for cid, ch, seg, touch, i1, p1, p2 in CUST:
    evt_seq += 1
    events.append((cid, touch, TOUCH_TYPE.get(ch, '广告曝光点击'), ch, None, None))
    if i1:
        events.append((cid, i1, I_TYPES[evt_seq % len(I_TYPES)], ch, None, None))
        # 二次兴趣行为（+2天，类型不同），丰富行为纹理
        d2 = f"{i1[:8]}{int(i1[8:]) + 2:02d}"
        if d2 <= '2025-12-05' and int(i1[8:]) + 2 <= {'2025-11': 30, '2025-12': 31}[i1[:7]]:
            events.append((cid, d2, I_TYPES[(evt_seq + 2) % len(I_TYPES)], ch, None, None))
    for od in (p1, p2):
        if od:
            order_seq += 1
            lo, hi = PRICE_BAND[seg]
            amt = round(rng.uniform(lo, hi), 1)
            events.append((cid, od, '支付订单', ch, amt, f'SO-2511-{order_seq:03d}'))
    # 无兴趣无购买的纯认知客户：~半数给第二次触点（重曝光，不改阶段）
    if i1 is None and p1 is None and int(cid[-2:]) % 2 == 0:
        d2 = f"{touch[:8]}{int(touch[8:]) + 4:02d}"
        if d2 <= '2025-12-05':
            events.append((cid, d2, '进店访问', ch, None, None))

events.sort(key=lambda e: (e[1], e[0]))
for k, e in enumerate(events, 1):
    events[k - 1] = (f'EV-{k:04d}',) + e

I_EVT = set(I_TYPES)
def stage_at(cid, snap):
    """累计口径：截至snap(含)已达最高阶段 L>P>I>A"""
    n_ord, has_i = 0, False
    for _, c, d, t, _, _, _ in events:
        if c == cid and d <= snap:
            if t == '支付订单':
                n_ord += 1
            elif t in I_EVT:
                has_i = True
    if n_ord >= 2:
        return '忠诚L'
    if n_ord == 1:
        return '购买P'
    if has_i:
        return '兴趣I'
    return '认知A'

cust_info = {cid: dict(ch=ch, seg=seg, touch=touch) for cid, ch, seg, touch, *_ in CUST}
stage_w = {w: {cid: stage_at(cid, snap) for cid, *_ in CUST} for w, snap in WEEKS.items()}
dist = {w: {s: sum(1 for c in stage_w[w] if stage_w[w][c] == s) for s in STAGES} for w in WEEKS}

n_orders = {cid: sum(1 for p in (p1, p2) if p) for cid, _, _, _, _, p1, p2 in CUST}
gmv = {cid: 0.0 for cid, *_ in CUST}
for _, c, d, t, _, amt, ono in events:
    if amt:
        gmv[c] += amt
total_gmv = round(sum(gmv.values()), 1)
total_orders = sum(n_orders.values())

def pct(a, b):
    return round(a / b * 100, 1)

# 漏斗指标（累计口径，分母=队列60人）
funnel = {}
for w in WEEKS:
    a, i, p, l = (dist[w][s] for s in STAGES)
    funnel[w] = dict(
        reach_i=pct(i + p + l, N),          # 兴趣渗透=阶段≥I
        reach_p=pct(p + l, N),              # 购买转化=阶段≥P
        loyal_pct=pct(l, N),                # 忠诚占比=L/N
        p2l=pct(l, p + l),                  # 购买→忠诚=L/(P+L)
        stuck_a=pct(a, N),                  # 认知滞留=A/N
    )

# 环比
wow = {}
wl = list(WEEKS)
for k in range(1, len(wl)):
    wow[f'{wl[k]}vs{wl[k-1]}'] = {s: dist[wl[k]][s] - dist[wl[k-1]][s] for s in STAGES}

# W1→W4 迁移矩阵
mig = {s1: {s2: 0 for s2 in STAGES} for s1 in STAGES}
for cid, *_ in CUST:
    mig[stage_w['W1'][cid]][stage_w['W4'][cid]] += 1

# 渠道×W4
CH = ['天猫国际', '抖音全球购', '京东国际', '小红书商城', '拼多多国际', '微信私域']
ch_stage = {c: {s: 0 for s in STAGES} for c in CH}
for cid, *_ in CUST:
    ch_stage[cust_info[cid]['ch']][stage_w['W4'][cid]] += 1
ch_total = {c: sum(ch_stage[c].values()) for c in CH}
ch_p = {c: pct(ch_stage[c]['购买P'] + ch_stage[c]['忠诚L'], ch_total[c]) for c in CH}

# 人群×W4
segs = ['孕晚期孕妈', '0-6月宝妈', '7-12月宝妈', '1-3岁宝妈']
seg_stat = {}
for sg in segs:
    ids = [cid for cid, *_ in CUST if cust_info[cid]['seg'] == sg]
    buy = sum(1 for cid in ids if stage_w['W4'][cid] in ('购买P', '忠诚L'))
    seg_stat[sg] = dict(n=len(ids), buy=buy, rate=pct(buy, len(ids)))

# 618基准（附件05给定数据，队列85人）
B618 = OrderedDict([
    ('W1(截至2025-06-22)', dict(A=28, I=30, P=22, L=5)),
    ('W2(截至2025-06-29)', dict(A=16, I=26, P=28, L=15)),
    ('W3(截至2025-07-06)', dict(A=13, I=22, P=30, L=20)),
    ('W4(截至2025-07-13)', dict(A=11, I=21, P=29, L=24)),
])
b618 = {}
for k, v in B618.items():
    assert sum(v.values()) == 85
    b618[k] = dict(reach_p=pct(v['P'] + v['L'], 85), p2l=pct(v['L'], v['P'] + v['L']),
                   stuck_a=pct(v['A'], 85))
GAP_W4 = round(abs(funnel['W4']['reach_p'] - b618['W4(截至2025-07-13)']['reach_p']), 1)

# 预警判定（AIPL-008~010）
t1 = '正常' if funnel['W4']['reach_p'] >= 55 else ('黄色关注' if funnel['W4']['reach_p'] >= 45 else '红色预警')
t2 = '正常' if funnel['W4']['stuck_a'] <= 15 else ('黄色关注' if funnel['W4']['stuck_a'] <= 25 else '红色预警')
t3 = '正常' if funnel['W4']['p2l'] >= 40 else ('黄色关注' if funnel['W4']['p2l'] >= 30 else '红色预警')
t4 = '正常' if GAP_W4 <= 5 else ('黄色关注' if GAP_W4 <= 10 else '红色预警')

stats = dict(
    N=N, total_orders=total_orders, total_gmv=total_gmv,
    buyers=len([c for c in n_orders if n_orders[c] >= 1]), loyal=dist['W4']['忠诚L'],
    dist=dist, funnel=funnel, wow=wow, mig=mig,
    ch_stage=ch_stage, ch_total=ch_total, ch_p=ch_p, seg_stat=seg_stat,
    b618={k: dict(**v, **b618[k]) for k, v in B618.items()},
    gap_w4=GAP_W4, t1=t1, t2=t2, t3=t3, t4=t4,
    events_n=len(events),
)
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print(json.dumps({k: stats[k] for k in ('dist', 'funnel', 'gap_w4', 't1', 't2', 't3', 't4')},
                 ensure_ascii=False, indent=1))

# ============ xlsx 输出 ============
def sheet(ws, title, headers, rows, widths, notes=None):
    write_title(ws, title, len(headers))
    r = 2
    if notes:
        for nt in notes:
            ws.cell(r, 1, nt)
            r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        ws.cell(r, j, h)
    style_header(ws, r, len(headers))
    for row in rows:
        r += 1
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v)
    autowidth(ws, widths)
    wrap_all(ws)

# ---------- 附件01 双11新客人群清单 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '新客人群清单'
rows = [[cid, cust_info[cid]['ch'], cust_info[cid]['seg'], cust_info[cid]['touch'],
         '双11大促拉新'] for cid, *_ in CUST]
sheet(ws, '棉朵BloomBaby · 双11大促新客人群清单（首触2025-11-01~11-11，共60人）',
      ['客户ID', '拉新渠道', '人群标签(宝宝月龄段)', '首次触点日期', '来源活动'],
      rows, [10, 14, 16, 14, 14],
      notes=['口径说明：①双11新客=首次品牌触点日期在2025-11-01~2025-11-11大促窗口内的客户（AIPL-006）；②拉新渠道=客户首次触点所在渠道；③人群标签按宝宝月龄段划分（孕晚期/0-6月/7-12月/1-3岁）；④行为事件流水见附件02，阶段判定口径见附件03。'])
wb.save(os.path.join(ATT, '附件01_双11新客人群清单.xlsx'))

# ---------- 附件02 行为事件流水 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '行为事件流水'
rows = [[e[0], e[1], e[2], e[3], e[4], e[5] if e[5] else '', e[6] if e[6] else ''] for e in events]
sheet(ws, '棉朵BloomBaby · 双11新客行为事件流水（2025-11-01~2025-12-07，CDP埋点导出）',
      ['事件ID', '客户ID', '事件日期', '事件类型', '事件渠道', '订单金额(USD)', '订单号'],
      rows, [10, 10, 12, 16, 14, 13, 14],
      notes=[f'口径说明：①覆盖全部60名双11新客截至2025-12-07的全部埋点事件，共{len(events)}条；②事件类型分三层——触点层(广告曝光点击/进店访问/直播间观看/笔记种草进店)、兴趣层(收藏商品/加入购物车/领取试用装/详情页深读≥90秒/咨询客服)、购买层(支付订单)；③仅支付订单带金额与订单号，金额为USD口径；④阶段判定以事件日期≤快照日的累计事件为准（AIPL-007）。'])
wb.save(os.path.join(ATT, '附件02_双11新客行为事件流水.xlsx'))

# ---------- 附件03 AIPL阶段定义与周监控口径 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '阶段定义与口径'
rules = [
    ['AIPL-001', '认知 Aware', '客户有≥1条触点事件（广告曝光点击/进店访问/直播间观看/笔记种草进店），且无任何兴趣行为与支付订单'],
    ['AIPL-002', '兴趣 Interest', '客户有≥1条兴趣行为（收藏商品/加入购物车/领取试用装/详情页深读≥90秒/咨询客服），且累计支付订单=0'],
    ['AIPL-003', '购买 Purchase', '累计支付订单数=1（首单已支付、尚未复购）'],
    ['AIPL-004', '忠诚 Loyal', '累计支付订单数≥2（监控窗口内完成复购即判定忠诚）'],
    ['AIPL-005', '判定优先级', '按L>P>I>A取客户截至快照日已达成的最高阶段；累计口径阶段只升不降；允许跨级跃迁（如A→P、I→L）'],
    ['AIPL-006', '监控队列', '双11新客=首次触点日期在2025-11-01~2025-11-11的客户，共60人（附件01），不含老客与11-12后新客'],
    ['AIPL-007', '周快照口径', 'W1=截至2025-11-16、W2=截至2025-11-23、W3=截至2025-11-30、W4=截至2025-12-07（每周日24:00）；各快照按累计事件独立重算'],
    ['AIPL-008', '预警阈值T1/T2', 'T1=W4累计购买转化率[(P+L)/60]：≥55%正常、45%~55%黄色关注、<45%红色预警；T2=W4认知滞留率[A/60]：≤15%正常、15%~25%黄色、>25%红色'],
    ['AIPL-009', '预警阈值T3', 'T3=购买→忠诚率[L/(P+L)]（W4口径）：≥40%正常、30%~40%黄色、<30%红色'],
    ['AIPL-010', '预警阈值T4与分母', 'T4=W4购买转化率与618同期基准(62.4%，附件05)差距：≤5pp正常、5~10pp黄色、>10pp红色；阶段占比分母=队列60人，渠道转化率分母=该渠道客户数，环比=相邻快照同口径差值'],
]
sheet(ws, '棉朵BloomBaby · AIPL阶段定义与周监控口径（2025-11版）',
      ['规则编号', '规则名称', '规则内容'], rules, [10, 16, 110],
      notes=['说明：①阶段判定以事件日期为准（非注册/入会日期）；②"兴趣行为"为去重口径——同类行为多次发生仍计为一次阶段跃迁条件；③618基准队列见附件05，仅用于T4同期对比。'])
wb.save(os.path.join(ATT, '附件03_AIPL阶段定义与周监控口径.xlsx'))

# ---------- 附件04 2025-11-16首期周快照 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'W1阶段快照'
rows = [[s, dist['W1'][s], pct(dist['W1'][s], N)] for s in STAGES]
rows += [['合计', N, 100.0],
         ['其中：累计支付客户(P+L)', dist['W1']['购买P'] + dist['W1']['忠诚L'],
          pct(dist['W1']['购买P'] + dist['W1']['忠诚L'], N)]]
sheet(ws, '棉朵BloomBaby · 2025-11-16首期周快照（CDP系统按AIPL-001~007导出）',
      ['阶段', '客户数', '占比(%)'], rows, [22, 10, 10],
      notes=['口径说明：①本快照由CDP系统在W1快照日（2025-11-16 24:00）按附件03同一套规则生成，作为周监控基线；②占比分母=队列60人；③W2~W4须由行为流水按同口径重算，并与本表环比。'])
wb.save(os.path.join(ATT, '附件04_2025-11-16首期周快照.xlsx'))

# ---------- 附件05 618新客队列同期转化基准 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '618同期基准'
hdr = ['监控周(快照日)', '认知A', '兴趣I', '购买P', '忠诚L', '购买转化率≥P(%)', '购买→忠诚率(%)', '认知滞留率(%)']
rows = []
for k, v in B618.items():
    rows.append([k, v['A'], v['I'], v['P'], v['L'], b618[k]['reach_p'], b618[k]['p2l'], b618[k]['stuck_a']])
sheet(ws, '棉朵BloomBaby · 618大促新客队列同期转化基准（队列85人，首触2025-06-01~06-18，数据仓库历史表）',
      hdr, rows, [18, 9, 9, 9, 9, 16, 14, 13],
      notes=['口径说明：①618队列=2025年618大促首触新客85人，按同一套AIPL规则（L=订单≥2）在其获客后第1~4周末快照；②各比率由阶段人数复算：购买转化率=(P+L)/85、购买→忠诚率=L/(P+L)、认知滞留率=A/85；③仅作双11队列同期对比基准（AIPL-010 T4）。'])
wb.save(os.path.join(ATT, '附件05_618新客队列同期转化基准.xlsx'))

# ---------- 交付物：双11新客AIPL转化漏斗周监控报告 ----------
wb = openpyxl.Workbook()
# S1 周度阶段分布与环比
ws = wb.active; ws.title = '周度阶段分布与环比'
hdr = ['阶段', 'W1(11-16)', 'W2(11-23)', 'W3(11-30)', 'W4(12-07)', 'W2环比', 'W3环比', 'W4环比', 'W4占比(%)']
rows = []
for s in STAGES:
    rows.append([s, dist['W1'][s], dist['W2'][s], dist['W3'][s], dist['W4'][s],
                 wow['W2vsW1'][s], wow['W3vsW2'][s], wow['W4vsW3'][s], pct(dist['W4'][s], N)])
rows.append(['合计', N, N, N, N, 0, 0, 0, 100.0])
sheet(ws, '双11新客AIPL阶段分布·四周快照与环比（队列60人，累计口径）',
      hdr, rows, [10, 11, 11, 11, 11, 9, 9, 9, 11],
      notes=['口径说明：①各快照独立按累计事件重算（AIPL-007），阶段只升不降；②环比=相邻快照客户数差值，反映阶段迁移净效果；③W4占比分母=60。'])
# S2 漏斗转化率
ws2 = wb.create_sheet('AIPL漏斗转化率')
hdr2 = ['漏斗指标', 'W1', 'W2', 'W3', 'W4', '口径/分母']
f = funnel
rows = [
    ['认知→兴趣渗透率(阶段≥I)', f"{f['W1']['reach_i']}%", f"{f['W2']['reach_i']}%", f"{f['W3']['reach_i']}%", f"{f['W4']['reach_i']}%", '(I+P+L)/60'],
    ['累计购买转化率(阶段≥P)', f"{f['W1']['reach_p']}%", f"{f['W2']['reach_p']}%", f"{f['W3']['reach_p']}%", f"{f['W4']['reach_p']}%", '(P+L)/60'],
    ['忠诚客户占比(阶段=L)', f"{f['W1']['loyal_pct']}%", f"{f['W2']['loyal_pct']}%", f"{f['W3']['loyal_pct']}%", f"{f['W4']['loyal_pct']}%", 'L/60'],
    ['购买→忠诚率(复购转化)', f"{f['W1']['p2l']}%", f"{f['W2']['p2l']}%", f"{f['W3']['p2l']}%", f"{f['W4']['p2l']}%", 'L/(P+L)'],
    ['认知滞留率(阶段=A)', f"{f['W1']['stuck_a']}%", f"{f['W2']['stuck_a']}%", f"{f['W3']['stuck_a']}%", f"{f['W4']['stuck_a']}%", 'A/60'],
    ['累计购买客户数', dist['W1']['购买P'] + dist['W1']['忠诚L'], dist['W2']['购买P'] + dist['W2']['忠诚L'], dist['W3']['购买P'] + dist['W3']['忠诚L'], dist['W4']['购买P'] + dist['W4']['忠诚L'], 'P+L人数'],
]
sheet(ws2, '双11新客AIPL漏斗转化率（周度累计口径）', hdr2, rows, [30, 9, 9, 9, 9, 14],
      notes=[f'口径说明：①各比率分母=队列60人（购买→忠诚率分母=当周购买客户P+L）；②队列累计支付订单{total_orders}笔、累计GMV ${total_gmv:,.1f}，购买客户人均{round(total_orders / stats["buyers"], 2)}单；③618同期基准见附件05。'])
# S3 阶段迁移矩阵
ws3 = wb.create_sheet('阶段迁移矩阵')
hdr3 = ['W1阶段＼W4阶段', '认知A', '兴趣I', '购买P', '忠诚L', 'W1合计']
rows = []
for s1 in STAGES:
    rows.append([s1] + [mig[s1][s2] for s2 in STAGES] + [sum(mig[s1].values())])
rows.append(['W4合计'] + [dist['W4'][s] for s in STAGES] + [N])
sheet(ws3, '阶段迁移矩阵：W1(11-16)→W4(12-07) 累计4周迁移', hdr3, rows, [16, 9, 9, 9, 9, 9],
      notes=['口径说明：①行=客户在W1快照的阶段，列=W4快照阶段，单元格=人数；②累计口径下阶段只升不降，矩阵上三角外为0属预期；③读法示例：W1处认知的21人中10人4周内仍停留认知、2人到兴趣、6人完成首购、3人已复购成忠诚。'])
# S4 渠道×阶段
ws4 = wb.create_sheet('渠道阶段分布')
hdr4 = ['拉新渠道', '客户数', '认知A', '兴趣I', '购买P', '忠诚L', '购买转化率≥P(%)', '忠诚占比(%)']
rows = []
for c in CH:
    d = ch_stage[c]
    rows.append([c, ch_total[c], d['认知A'], d['兴趣I'], d['购买P'], d['忠诚L'], ch_p[c],
                 pct(d['忠诚L'], ch_total[c])])
rows.append(['合计', N, dist['W4']['认知A'], dist['W4']['兴趣I'], dist['W4']['购买P'], dist['W4']['忠诚L'],
             funnel['W4']['reach_p'], funnel['W4']['loyal_pct']])
sheet(ws4, '拉新渠道×AIPL阶段分布（W4=2025-12-07）', hdr4, rows, [14, 9, 9, 9, 9, 9, 16, 12],
      notes=['口径说明：①按附件01拉新渠道统计；②购买转化率=(P+L)÷该渠道客户数，渠道分母不同、横向比较注意样本量；③忠诚占比=L÷该渠道客户数。'])
# S5 客户明细
ws5 = wb.create_sheet('客户明细')
hdr5 = ['客户ID', '拉新渠道', '人群标签', '首触日期', '订单数', '累计GMV(USD)', 'W1(11-16)', 'W2(11-23)', 'W3(11-30)', 'W4(12-07)']
rows = []
for cid, *_ in CUST:
    rows.append([cid, cust_info[cid]['ch'], cust_info[cid]['seg'], cust_info[cid]['touch'],
                 n_orders[cid], round(gmv[cid], 1)] + [stage_w[w][cid] for w in WEEKS])
sheet(ws5, '双11新客·客户级AIPL阶段判定明细（60行，四周快照）', hdr5, rows,
      [10, 13, 13, 12, 8, 13, 11, 11, 11, 11],
      notes=['口径说明：①阶段按AIPL-001~005判定（L=订单≥2>P=订单1>I=有兴趣>A=仅触点）；②订单数与GMV为截至2025-12-07累计值，可由附件02复算；③阶段只升不降。'])
# S6 预警与建议
ws6 = wb.create_sheet('预警与建议')
hdr6 = ['预警编号', '监控指标', '阈值规则', '实际值', '判定', '建议动作']
arows = [
    ['T1', 'W4累计购买转化率(≥P)', '≥55%正常/45~55%黄/<45%红(AIPL-008)',
     f"{funnel['W4']['reach_p']}% ({dist['W4']['购买P'] + dist['W4']['忠诚L']}/60)", t1,
     '正常：W4购买转化58.3%达55%阈值；继续追踪12月圣诞季能否追上618同期62.4%'],
    ['T2', 'W4认知滞留率(仍处A)', '≤15%正常/15~25%黄/>25%红(AIPL-008)',
     f"{funnel['W4']['stuck_a']}% ({dist['W4']['认知A']}/60)", t2,
     '黄色关注：10名客户4周仍停留纯认知层，其中拼多多国际/小红书渠道合计6人；建议对滞留客户做一次试用装/新人券定向召回，下期复核'],
    ['T3', '购买→忠诚率(复购转化)', '≥40%正常/30~40%黄/<30%红(AIPL-009)',
     f"{funnel['W4']['p2l']}% ({dist['W4']['忠诚L']}/{dist['W4']['购买P'] + dist['W4']['忠诚L']})", t3,
     '黄色关注：22名单购客户尚未复购；建议启动首购后30天复购培育旅程（母婴消耗品补货提醒+复购券），目标W6回到≥40%'],
    ['T4', 'W4购买转化率vs618同期', '差距≤5pp正常/5~10pp黄/>10pp红(AIPL-010)',
     f"差距{GAP_W4}pp (58.3% vs 62.4%)", t4,
     '正常：差距4.1pp在阈值内；但购买→忠诚率与618同期45.3%差8.2pp，印证T3黄色——双11拉新的价格敏感客复购质量偏弱'],
]
sheet(ws6, '阶段监控预警判定与建议（阈值见AIPL-008~010）', hdr6, arows,
      [8, 24, 40, 26, 10, 66],
      notes=['说明：①判定=正常/黄色关注/红色预警；②本期合计正常2项(T1/T4)、黄色关注2项(T2/T3)、红色0项；③建议动作供客户生命周期运营团队排期参考。'])
wb.save(os.path.join(DEL, '双11新客AIPL转化漏斗周监控报告.xlsx'))

print('FILES WRITTEN')
for fn in sorted(os.listdir(ATT)):
    print(' att:', fn)
print(' del:', os.listdir(DEL))
print(' events:', len(events), 'orders:', total_orders, 'gmv:', total_gmv)
