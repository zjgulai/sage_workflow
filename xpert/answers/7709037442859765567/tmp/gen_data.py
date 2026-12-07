#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037442859765567 评估体验问题影响：FF-1102 辅食米粉「夹生/颗粒硬」事件影响评估
# 场景：2026Q1 棉朵BloomBaby FF-1102 混合谷物米粉在 Amazon EU / Shopify独立站(EU)
#       集中「夹生/颗粒硬」投诉，商品与供应链中心 2026-02-09 定性为体验问题事件。
# 窗口：基线期 2026-01-12~02-08(28天) / 事件期 2026-02-09~03-08(28天) /
#       事件早期 02-09~02-22 / 事件延续 02-23~03-08 / 观察尾期 03-09~03-22(14天)
# 产出：attachments×5 + deliverables×1 + tmp/stats.json（全部指标自下而上实算）
import io, os, sys, json, math, random, zipfile, datetime as dt
import xml.etree.ElementTree as ET
sys.path.insert(0, '/Users/pray/project/xpert/tmp/package_template')
from xlsx_common import style_header, autowidth, write_title, wrap_all
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

SECT_FONT = Font(bold=True, size=11)

TID = '7709037442859765567'
BASE = f'/Users/pray/project/xpert/answers/{TID}'
ATT = f'{BASE}/attachments'
DEL = f'{BASE}/deliverables'
TMP = f'{BASE}/tmp'
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

SEED = 20260209
rng = random.Random(SEED)

# ============================================================
# 常量：SKU / 渠道 / 窗口 / 汇率 / 标签组
# ============================================================
SKUS = {
    'FF-1102': {'name': '棉朵BloomBaby 混合谷物米粉（3段）300g', 'cat': '辅食米粉',
                'price_eur': 12.90, 'cost_eur': 3.50, 'freight_eur': 0.70},
    'FF-1101': {'name': '棉朵BloomBaby 原味米粉（3段）300g', 'cat': '辅食米粉',
                'price_eur': 11.90, 'cost_eur': 3.20, 'freight_eur': 0.60},
    'FF-1103': {'name': '棉朵BloomBaby 有机米粉（3段）300g', 'cat': '辅食米粉',
                'price_eur': 14.50, 'cost_eur': 4.30, 'freight_eur': 0.80},
    'FF-1104': {'name': '棉朵BloomBaby 藜麦米粉（3段）300g', 'cat': '辅食米粉',
                'price_eur': 13.90, 'cost_eur': 3.90, 'freight_eur': 0.70},
}
TARGET = 'FF-1102'
CTRL = ('FF-1101', 'FF-1103', 'FF-1104')
ALL_SKUS = (TARGET,) + CTRL

CHANNELS = ['Amazon EU', 'Shopify独立站']
CH_W = {'Amazon EU': 0.60, 'Shopify独立站': 0.40}
# 工单导出为渠道本地时间：Amazon EU=CET(UTC+1)；Shopify独立站=UTC
CH_TZ_OFFSET = {'Amazon EU': 1, 'Shopify独立站': 0}
# 币种：Amazon EU 全 EUR；Shopify独立站 EUR 72% / CNY 28%
FX = {'EUR': 7.80, 'CNY': 1.0}
COUNTRIES_AMZ = ['DE', 'FR', 'IT', 'ES', 'NL', 'BE']
COUNTRIES_SF = ['DE', 'FR', 'UK', 'IT', 'ES', 'NL', 'BE', 'AT']
COUNTRY_W = {'DE': .34, 'FR': .15, 'IT': .12, 'ES': .11, 'NL': .09, 'BE': .06,
             'UK': .08, 'AT': .05}

# 口感专项关键词（附件01口径 M-007；匹配标题+正文，小写）
KW_TASTE = ['夹生', '颗粒硬', '硬粒', '生粉', '没煮熟', '嚼不烂', 'grainy', 'gritty',
            'undercooked', 'hard bits', 'lumpy', 'chalky', 'crunchy', 'not cooked',
            'klumpig', 'unfertig', ' Körnung'.strip(), 'hart']
# 工单口感标签组（附件01口径 M-008）
TASTE_LABELS = {'口感异常', '夹生未熟', '颗粒发硬', '吞咽困难', '糊口感'}
# 退货原因码（附件05口径）
REASON_TASTE = '口感异常-夹生/颗粒硬'

# 窗口（均为闭区间，基线/事件期各28天=4个自然周）
W_BASE = (dt.date(2026, 1, 12), dt.date(2026, 2, 8))
W_EV = (dt.date(2026, 2, 9), dt.date(2026, 3, 8))
W_EARLY = (dt.date(2026, 2, 9), dt.date(2026, 2, 22))
W_LATE = (dt.date(2026, 2, 23), dt.date(2026, 3, 8))
W_TAIL = (dt.date(2026, 3, 9), dt.date(2026, 3, 22))
EVENT_START = dt.date(2026, 2, 9)

def d_days(t0, t1): return (t1 - t0).days + 1
DAYS_BASE = d_days(*W_BASE)   # 28
DAYS_EV = d_days(*W_EV)       # 28
DAYS_EARLY = d_days(*W_EARLY) # 14
DAYS_LATE = d_days(*W_LATE)   # 14
DAYS_TAIL = d_days(*W_TAIL)   # 14

def rdate(t0, t1):
    return t0 + dt.timedelta(days=rng.randint(0, (t1 - t0).days))

def rdt(t0, t1):
    return dt.datetime.combine(rdate(t0, t1), dt.time(0, 0)) + dt.timedelta(
        hours=rng.randint(0, 23), minutes=rng.randint(0, 59), seconds=rng.randint(0, 59))

def wc(pairs):
    tot = sum(w for _, w in pairs)
    x = rng.random() * tot
    for v, w in pairs:
        x -= w
        if x <= 0:
            return v
    return pairs[-1][0]

def pick_channel():
    return wc([(c, w) for c, w in CH_W.items()])

def pick_country(ch):
    pool = COUNTRIES_AMZ if ch == 'Amazon EU' else COUNTRIES_SF
    return wc([(c, COUNTRY_W[c]) for c in pool])

def pick_sku():
    return wc([(s, {'FF-1102': .30, 'FF-1101': .26, 'FF-1103': .20, 'FF-1104': .24}[s])
               for s in ALL_SKUS])

def pick_ccy(ch):
    if ch == 'Amazon EU':
        return 'EUR'
    return 'EUR' if rng.random() < 0.72 else 'CNY'

def cny(amt, ccy):
    return round(float(amt) * FX.get(ccy, 7.80), 2)

# ============================================================
# 1) 订单销售明细（2026-01-12 ~ 03-22，含尾期噪声）
#    FF-1102 事件期日均件数显著低于对照组趋势 → GMV 下滑可测
# ============================================================
# 各SKU各窗口日均订单基数（件/单， Poisson抖动）
ORDER_RATE = {  # (pre日均, post日均, tail日均) —— 单量/天
    'FF-1102': (9.0, 7.3, 7.2),
    'FF-1101': (6.0, 6.5, 6.5),
    'FF-1103': (4.6, 5.0, 5.0),
    'FF-1104': (5.2, 5.6, 5.6),
}
FULFILL_W = [('已妥投', .86), ('运输中', .07), ('已取消', .04), ('签收异常', .03)]
QTY_W = [(1, .78), (2, .17), (3, .05)]
COUNTRY_OF_CH = {}

def order_rate(sku, day):
    pre, post, tail = ORDER_RATE[sku]
    if day < EVENT_START: r = pre
    elif day <= W_EV[1]: r = post
    else: r = tail
    # 事件初期(02-09~02-15) FF-1102 下滑更陡，模拟口碑即时反应
    if sku == TARGET and W_EV[0] <= day <= dt.date(2026, 2, 15):
        r *= 0.82
    return r * (0.8 + 0.4 * rng.random())

orders = []
_oid = {'Amazon EU': 0, 'Shopify独立站': 0}
for day in [W_BASE[0] + dt.timedelta(days=i) for i in range((W_TAIL[1] - W_BASE[0]).days + 1)]:
    for sku in ALL_SKUS:
        n = int(round(order_rate(sku, day) * (0.55 + 0.9 * rng.random())))
        # 保底：rate*0.55~1.45 抖动，至少让小SKU有零星单
        for _ in range(n):
            ch = pick_channel()
            ccy = pick_ccy(ch)
            qty = wc(QTY_W)
            price = SKUS[sku]['price_eur'] if ccy == 'EUR' else round(SKUS[sku]['price_eur'] * FX['EUR'], 2)
            amt = round(price * qty, 2)
            t = rdt(day, day)
            status = wc(FULFILL_W)
            deliv = ''
            if status == '已妥投':
                deliv = (t + dt.timedelta(days=rng.randint(2, 6),
                                           hours=rng.randint(0, 23))).strftime('%Y-%m-%d %H:%M:%S')
            _oid[ch] += 1
            prefix = 'AE' if ch == 'Amazon EU' else 'SE'
            orders.append({
                '订单号': f'{prefix}-2026{day.strftime("%m%d")}-{_oid[ch]:04d}',
                '下单时间': t.strftime('%Y-%m-%d %H:%M:%S'),
                '渠道': ch, '国家': pick_country(ch), '品类': SKUS[sku]['cat'], 'SKU': sku,
                '商品名称': SKUS[sku]['name'], '件数': qty,
                '订单金额': amt, '币种': ccy,
                '履约状态': status, '签收异常类型': '外包装破损' if status == '签收异常' else '',
                '妥投时间': deliv,
            })
orders.sort(key=lambda r: r['下单时间'])
# 重排序号保证唯一（同日同时段多渠道可能撞号——加全局序号后缀）
for i, o in enumerate(orders):
    o['订单号'] = o['订单号'] + f'-{i % 997:03d}'
print('orders:', len(orders))

# ============================================================
# 2) 商品评论明细（2026-01-05 ~ 03-29，含窗口外滞后噪声与无效星级）
# ============================================================
STAR_DIST = {
    # (pre, early, late, tail) 每组 {星级:权重}
    'FF-1102': {
        'pre':   {5: .50, 4: .33, 3: .09, 2: .05, 1: .03},
        'early': {5: .12, 4: .30, 3: .16, 2: .24, 1: .18},
        'late':  {5: .26, 4: .44, 3: .14, 2: .10, 1: .06},
        'tail':  {5: .20, 4: .38, 3: .16, 2: .14, 1: .12},
    },
    'CTRL': {
        'pre':   {5: .46, 4: .36, 3: .10, 2: .06, 1: .02},
        'early': {5: .45, 4: .37, 3: .10, 2: .06, 1: .02},
        'late':  {5: .45, 4: .37, 3: .10, 2: .06, 1: .02},
        'tail':  {5: .45, 4: .37, 3: .10, 2: .06, 1: .02},
    },
}
# 口感专项评论星级分布（文本含口感关键词）
KW_STAR = {1: .42, 2: .30, 3: .20, 4: .08}
# 口感专项评论出现概率（按组）
KW_PROB = {('FF-1102', 'pre'): .035, ('FF-1102', 'early'): .42, ('FF-1102', 'late'): .34,
           ('FF-1102', 'tail'): .30}
for s in CTRL:
    for p in ('pre', 'early', 'late', 'tail'):
        KW_PROB[(s, p)] = .022

# 评论数量目标（每组有效样本目标；另加~2%无效星级噪声）
REV_PLAN = {
    'FF-1102': {'pre': 240, 'early': 118, 'late': 112, 'tail': 26},
    'FF-1101': {'pre': 175, 'early': 92, 'late': 92, 'tail': 14},
    'FF-1103': {'pre': 168, 'early': 88, 'late': 88, 'tail': 13},
    'FF-1104': {'pre': 178, 'early': 93, 'late': 93, 'tail': 14},
}
REV_WIN = {'pre': (dt.date(2026, 1, 5), W_BASE[1]),
           'early': W_EARLY, 'late': W_LATE, 'tail': W_TAIL}

T_POS_EN = [
    'My little one loves it, easy to mix', 'Smooth texture, no lumps at all',
    'Great for busy mornings, prep in 2 minutes', 'Baby finished the whole bowl',
    'Will definitely repurchase', 'Nice mild taste, gentle on tummy',
    'Good value for money', 'Comes with a measuring scoop, very handy',
    'Texture is smooth after proper mixing', 'Our go-to breakfast cereal now',
]
T_NEU_EN = [
    'Okay overall but texture can be thick', 'Decent product, my baby is picky',
    'Fine for the price, nothing special', 'Takes a bit more water than expected',
    'Acceptable, would buy again maybe', 'Mixed feelings, depends on the batch',
]
T_NEG_EN = [
    'Packaging arrived torn, sad', 'Took too long to deliver', 'Taste is too sweet for my baby',
    'Jar seal was broken on arrival', 'Not what I expected from the photos',
    'Smelled off when opened', 'Instructions were confusing',
]
T_KW_EN = [
    'Grains stayed hard and gritty, baby struggled', 'Undercooked texture with hard bits',
    'Very grainy, not smooth at all', 'Lumpy powder would not blend properly',
    'Chalky hard particles in the mix', 'Did not soften even after longer cooking',
    'Crunchy bits in the porridge', 'Hard grain texture, not suitable for baby',
    'Feels not cooked through', 'Gravel-like gritty texture',
]
T_POS_DE = [
    'Mein Kind liebt es, einfach zuzubereiten', 'Creige Konsistenz, keine Klumpen',
    'Perfekt für stressige Morgen', 'Werde definitiv nachbestellen',
]
T_NEG_DE = [
    'Verpackung kam beschädigt an', 'Lieferung hat zu lange gedauert',
    'Zu süß für mein Baby', 'Deckel war beim Öffnen undicht',
]
T_KW_DE = [
    'Körnige Textur, Körner bleiben hart', 'Nicht gar geworden, harte Partikel',
    'Klumpiger Brei trotz langem Rühren', 'Unfertige Körnung, baby kann es nicht schlucken',
]

def review_text(sku, period, star, kw):
    de = (pick_channel() == 'Amazon EU' and rng.random() < .16)
    if kw:
        return (rng.choice(T_KW_DE) if de else rng.choice(T_KW_EN))
    if star >= 4:
        return rng.choice(T_POS_DE if de else T_POS_EN)
    if star == 3:
        return rng.choice(T_NEU_EN)
    return rng.choice(T_NEG_DE if de else T_NEG_EN)

reviews = []
_rid = 0
orders_by_sku = {}
for o in orders:
    orders_by_sku.setdefault(o['SKU'], []).append(o)
for sku, lst in orders_by_sku.items():
    lst.sort(key=lambda r: r['下单时间'])

for sku in ALL_SKUS:
    dist_map = STAR_DIST[sku] if sku == TARGET else STAR_DIST['CTRL']
    for period, n_target in REV_PLAN[sku].items():
        t0, t1 = REV_WIN[period]
        n = n_target + int(n_target * 0.02)  # ~2% 无效星级
        for _ in range(n):
            _rid += 1
            is_kw = rng.random() < KW_PROB.get((sku, period), 0)
            # 先定是否无效星级（2%）
            invalid = rng.random() < 0.02
            if invalid:
                star = rng.choice(['0', '6', '—', '4.5'])
            elif is_kw:
                star = wc(list(KW_STAR.items()))
            else:
                star = wc(list(dist_map[period].items()))
            title = ''
            if isinstance(star, int) and star <= 2:
                title = rng.choice(['Disappointed', 'Not smooth', 'Quality issue', 'Brei zu hart', 'Körnung'])
            elif isinstance(star, int) and star >= 4:
                title = rng.choice(['Love it', 'Great buy', 'Baby approved', 'Sehr gut', 'Top'] )
            else:
                title = rng.choice(['Okay', 'Decent', 'Mixed', 'Geht so'])
            body = review_text(sku, period, star if isinstance(star, int) else 3, is_kw)
            verified = '是' if rng.random() < 0.92 else '否'
            linked = ''
            if verified == '是' and orders_by_sku.get(sku):
                cand = [o for o in orders_by_sku[sku]
                        if o['下单时间'] <= f'{t1.isoformat()} 23:59:59']
                linked = rng.choice(cand)['订单号'] if cand else ''
            ch = pick_channel()
            reviews.append({
                '评论ID': f'RV-{_rid:05d}', 'SKU': sku, '商品名称': SKUS[sku]['name'],
                '品类': SKUS[sku]['cat'], '渠道': ch, '国家': pick_country(ch),
                '星级': star, '标题': title, '正文': body,
                '有用数': int(min(80, rng.expovariate(0.16))),
                '日期': rdate(t0, t1).isoformat(),
                '已验证购买': verified, '关联订单号': linked,
            })
reviews.sort(key=lambda r: (r['SKU'], r['日期'], r['评论ID']))
print('reviews:', len(reviews))

# ============================================================
# 3) 客服工单明细（2026-01-12 ~ 03-22，本地时间导出）
# ============================================================
TICKET_LABELS = ['物流时效', '包装破损', '使用方法咨询', '过敏不适咨询', '退款退货进度',
                 '产品功效咨询', '好评回访', '其他售后'] + sorted(TASTE_LABELS)
LABEL_DESC = {
    '物流时效': '包裹未按时送达/物流查询', '包装破损': '外包装或罐体运输破损',
    '使用方法咨询': '冲调比例/喂养月龄等使用咨询', '过敏不适咨询': '疑似过敏/不适反映',
    '退款退货进度': '退换货/退款进度查询', '产品功效咨询': '营养/口感功效咨询',
    '好评回访': '回访满意度/好评邀请回复', '其他售后': '其他售后问题',
    '口感异常': '冲调后口感异常（偏稀/结块/异物感）', '夹生未熟': '反馈米粉夹生/未煮熟感',
    '颗粒发硬': '反馈颗粒发硬/嚼不烂', '吞咽困难': '反馈宝宝吞咽困难/噎住',
    '糊口感': '反馈糊口/粘喉感',
}
LABEL_W_BASE = {'物流时效': .20, '包装破损': .08, '使用方法咨询': .18, '过敏不适咨询': .05,
                '退款退货进度': .12, '产品功效咨询': .14, '好评回访': .11, '其他售后': .08,
                '口感异常': .02, '夹生未熟': .01, '颗粒发硬': .01, '吞咽困难': .005, '糊口感': .005}
LABEL_W_POST = {'物流时效': .07, '包装破损': .03, '使用方法咨询': .05, '过敏不适咨询': .04,
                '退款退货进度': .23, '产品功效咨询': .03, '好评回访': .02, '其他售后': .02,
                '口感异常': .30, '夹生未熟': .12, '颗粒发硬': .09, '吞咽困难': .06, '糊口感': .05}
CTRL_LABEL_W = dict(LABEL_W_BASE)
# 对照组事件期口感标签保持基线水平（各标签权重不变）

# 工单日产生量（每SKU每天期望值）
TICKET_RATE = {  # (pre, post, tail) 张/天
    'FF-1102': (4.2, 11.6, 9.5),
    'FF-1101': (1.7, 1.8, 1.8),
    'FF-1103': (1.4, 1.5, 1.5),
    'FF-1104': (1.6, 1.7, 1.7),
}
STATUS_W = [('待处理', .12), ('处理中', .30), ('已解决', .45), ('已关闭', .13)]
PRIO_W = [('低', .30), ('中', .45), ('高', .20), ('紧急', .05)]
SRC_W = [('在线客服', .55), ('平台消息', .25), ('邮件', .12), ('电话', .08)]

def ticket_rate(sku, day):
    pre, post, tail = TICKET_RATE[sku]
    r = pre if day < EVENT_START else (post if day <= W_EV[1] else tail)
    if sku == TARGET and W_EV[0] <= day <= dt.date(2026, 2, 15):
        r *= 0.85
    return r * (0.7 + 0.6 * rng.random())

def label_for(sku, day):
    post = EVENT_START <= day <= W_EV[1]
    if sku == TARGET and post:
        w = LABEL_W_POST
    else:
        w = LABEL_W_BASE
    return wc(list(w.items()))

tickets = []
_tid = 0
_t0, _t1 = W_BASE[0], W_TAIL[1]
for day in [_t0 + dt.timedelta(days=i) for i in range((_t1 - _t0).days + 1)]:
    for sku in ALL_SKUS:
        n = int(round(ticket_rate(sku, day) * (0.6 + 0.8 * rng.random())))
        for _ in range(n):
            _tid += 1
            label = label_for(sku, day)
            flag_test = '是' if rng.random() < 0.015 else '否'
            flag_spam = '是' if rng.random() < 0.012 else '否'
            prio = wc(PRIO_W)
            if sku == TARGET and label in TASTE_LABELS and EVENT_START <= day <= W_EV[1]:
                prio = wc([('高', .45), ('紧急', .35), ('中', .18), ('低', .02)])
            utc_t = rdt(day, day)
            ch = pick_channel()
            local_t = utc_t + dt.timedelta(hours=CH_TZ_OFFSET[ch])
            tickets.append({
                '工单号': f'TK-{_tid:05d}', '渠道': ch,
                '创建时间': local_t.strftime('%Y-%m-%d %H:%M:%S'),
                '问题分类_标签': label, '问题描述': LABEL_DESC[label] + '（' + SKUS[sku]['name'] + '）',
                'SKU': sku, '商品品类': SKUS[sku]['cat'], '优先级': prio,
                '状态': wc(STATUS_W), '来源': wc(SRC_W),
                '是否测试单': flag_test, '是否垃圾邮件': flag_spam,
                '_utc': utc_t.strftime('%Y-%m-%d %H:%M:%S'),
            })
tickets.sort(key=lambda r: r['_utc'])
for t in tickets:
    del t['_utc']
print('tickets:', len(tickets))

# ============================================================
# 4) 退货退款明细（申请日期 2026-01-12 ~ 03-29）
# ============================================================
RET_W_BASE = [('退货退款', .74), ('换货', .17), ('仅退款', .09)]
RET_W_POST = [('退货退款', .80), ('换货', .12), ('仅退款', .08)]
REASON_W = {
    'base': [('口感异常-夹生/颗粒硬', .04), ('物流破损', .14), ('规格不符', .10),
             ('主观不喜欢', .30), ('过敏不适', .07), ('其他', .35)],
    'taste': [('口感异常-夹生/颗粒硬', .62), ('物流破损', .05), ('规格不符', .04),
              ('主观不喜欢', .10), ('过敏不适', .09), ('其他', .10)],
}
RET_STATUS_W = [('已完成', .68), ('审核中', .20), ('已拒绝', .12)]
# 各SKU退货申请量目标（按窗口分）
RET_PLAN = {
    'FF-1102': {'pre': 18, 'post_win': 55, 'tail': 18},
    'FF-1101': {'pre': 12, 'win': 13, 'tail': 4},
    'FF-1103': {'pre': 9, 'win': 10, 'tail': 4},
    'FF-1104': {'pre': 11, 'win': 12, 'tail': 4},
}
# period→窗口：pre=基线期；post_win/win=事件期；tail=尾期(03-09~03-29)
RET_PERIOD_WIN = {'pre': W_BASE, 'post_win': W_EV, 'win': W_EV}
RET_TAIL_EXT = (dt.date(2026, 3, 9), dt.date(2026, 3, 29))

returns = []
_rtid = 0
for sku in ALL_SKUS:
    plan = RET_PLAN[sku]
    is_t = (sku == TARGET)
    for period, cnt in plan.items():
        win = RET_PERIOD_WIN.get(period, RET_TAIL_EXT)
        for _ in range(cnt):
            _rtid += 1
            adate = rdate(*win)
            in_event_win = (period in ('post_win', 'win'))
            rtype = wc(RET_W_POST if (is_t and in_event_win) else RET_W_BASE)
            taste_dom = is_t and in_event_win and rtype == '退货退款'
            reason = wc(REASON_W['taste'] if taste_dom else REASON_W['base'])
            status = wc(RET_STATUS_W)
            # 关联订单：同SKU、下单早于申请日
            cand = [o for o in orders_by_sku[sku]
                    if o['下单时间'][:10] < adate.isoformat()]
            linked = rng.choice(cand)['订单号'] if cand else ''
            ch = pick_channel()
            ccy = pick_ccy(ch)
            qty = wc(QTY_W)
            price = SKUS[sku]['price_eur'] if ccy == 'EUR' else round(SKUS[sku]['price_eur'] * FX['EUR'], 2)
            apply_amt = round(price * qty * rng.uniform(0.85, 1.0), 2)
            actual_amt = apply_amt if status in ('已完成', '审核中') else 0.0
            returns.append({
                '退货单号': f'RT-{_rtid:05d}', '订单号': linked, 'SKU': sku,
                '品类': SKUS[sku]['cat'], '渠道': ch, '国家': pick_country(ch),
                '币种': ccy, '类型': rtype, '原因码': reason,
                '申请日期': adate.isoformat(), '件数': qty,
                '申请退款金额': apply_amt, '实际退款金额': round(actual_amt, 2),
                '状态': status,
            })
returns.sort(key=lambda r: (r['SKU'], r['申请日期'], r['退货单号']))
print('returns:', len(returns))

# ============================================================
# 5) NPS 调研样本（调查日期 2026-01-12 ~ 03-22）
# ============================================================
NPS_PLAN = {
    'FF-1102': {'pre': 185, 'early': 105, 'late': 100, 'tail': 22},
    'FF-1101': {'pre': 150, 'early': 80, 'late': 80, 'tail': 12},
    'FF-1103': {'pre': 145, 'early': 76, 'late': 76, 'tail': 11},
    'FF-1104': {'pre': 152, 'early': 80, 'late': 80, 'tail': 12},
}
NPS_SCORE = {
    'FF-1102': {
        'pre':   [(9, .30), (10, .30), (7, .13), (8, .12), (6, .05), (5, .04), (4, .03), (3, .02), (2, .005), (1, .005), (0, .0)],
        'early': [(9, .14), (10, .12), (7, .10), (8, .10), (6, .10), (5, .12), (4, .12), (3, .10), (2, .05), (1, .03), (0, .02)],
        'late':  [(9, .20), (10, .18), (7, .12), (8, .12), (6, .08), (5, .09), (4, .09), (3, .06), (2, .03), (1, .02), (0, .01)],
        'tail':  [(9, .22), (10, .20), (7, .12), (8, .12), (6, .08), (5, .08), (4, .07), (3, .05), (2, .03), (1, .02), (0, .01)],
    },
    'CTRL': {
        'pre':   [(9, .30), (10, .28), (7, .14), (8, .13), (6, .06), (5, .04), (4, .03), (3, .015), (2, .005), (1, .005), (0, .0)],
        'early': [(9, .30), (10, .28), (7, .14), (8, .13), (6, .06), (5, .04), (4, .03), (3, .015), (2, .005), (1, .005), (0, .0)],
        'late':  [(9, .30), (10, .28), (7, .14), (8, .13), (6, .06), (5, .04), (4, .03), (3, .015), (2, .005), (1, .005), (0, .0)],
        'tail':  [(9, .30), (10, .28), (7, .14), (8, .13), (6, .06), (5, .04), (4, .03), (3, .015), (2, .005), (1, .005), (0, .0)],
    },
}
NPS_WIN = {'pre': (dt.date(2026, 1, 12), W_BASE[1]),
           'early': W_EARLY, 'late': W_LATE, 'tail': W_TAIL}
NPS_SRC = [('妥投回访', .72), ('客服回访', .28)]

nps_rows = []
_nid = 0
for sku in ALL_SKUS:
    smap = NPS_SCORE[sku] if sku == TARGET else NPS_SCORE['CTRL']
    for period, n_target in NPS_PLAN[sku].items():
        t0, t1 = NPS_WIN[period]
        for _ in range(n_target):
            _nid += 1
            score = wc(smap[period])
            dup = '是' if rng.random() < 0.012 else '否'
            inv = '是' if rng.random() < 0.008 else '否'
            fb = ''
            if score <= 6 and rng.random() < 0.45:
                if sku == TARGET and period in ('early', 'late', 'tail') and rng.random() < 0.55:
                    fb = rng.choice(T_KW_EN + T_KW_DE)
                else:
                    fb = rng.choice(T_NEG_EN + ['Too costly', 'Not for us', 'Would not buy again'])
            elif score >= 9 and rng.random() < 0.3:
                fb = rng.choice(T_POS_EN)
            ch = pick_channel()
            nps_rows.append({
                '样本ID': f'NPS-{_nid:05d}', '渠道': ch, 'SKU': sku, '品类': SKUS[sku]['cat'],
                '调查日期': rdate(t0, t1).isoformat(), '评分': score,
                '是否重复提交': dup, '是否无效样本': inv, '来源': wc(NPS_SRC),
                '开放反馈': fb,
            })
nps_rows.sort(key=lambda r: (r['SKU'], r['调查日期'], r['样本ID']))
print('nps:', len(nps_rows))

# ============================================================
# 6) 客服补偿记录（补偿日期 2026-01-12 ~ 03-29）
# ============================================================
COMP_PLAN = {'FF-1102': {'pre': 10, 'post_win': 82, 'tail': 16},
             'FF-1101': {'pre': 4, 'win': 5, 'tail': 2},
             'FF-1103': {'pre': 3, 'win': 4, 'tail': 2},
             'FF-1104': {'pre': 4, 'win': 4, 'tail': 2}}
COMP_TYPE_W = [('退款补偿', .46), ('优惠券补偿', .30), ('换货补差', .16), ('物流补偿', .08)]
COMP_AMT = {'退款补偿': (5, 25), '优惠券补偿': (3, 12), '换货补差': (2, 10), '物流补偿': (3, 15)}
COMP_REASON = {
    'taste': '口感投诉安抚补偿（夹生/颗粒硬反馈）',
    'other': '常规售后补偿',
}
comp_rows = []
_cid = 0
for sku in ALL_SKUS:
    is_t = sku == TARGET
    for period, cnt in COMP_PLAN[sku].items():
        win = W_BASE if period == 'pre' else (W_EV if period == 'post_win' else RET_TAIL_EXT)
        for _ in range(cnt):
            _cid += 1
            ctype = wc(COMP_TYPE_W)
            lo, hi = COMP_AMT[ctype]
            ch = pick_channel()
            ccy = pick_ccy(ch)
            amt = round(rng.uniform(lo, hi), 2)
            reason = COMP_REASON['taste'] if (is_t and period == 'post_win' and rng.random() < .8) else COMP_REASON['other']
            comp_rows.append({
                '补偿单号': f'CP-{_cid:05d}', 'SKU': sku, '品类': SKUS[sku]['cat'],
                '渠道': ch, '补偿日期': rdate(*win).isoformat(),
                '补偿类型': ctype, '金额': amt, '币种': ccy, '原因说明': reason,
            })
comp_rows.sort(key=lambda r: (r['SKU'], r['补偿日期'], r['补偿单号']))
print('comp:', len(comp_rows))

# ============================================================
# 7) 指标计算（全部自下而上，写 stats.json）
# ============================================================
def pdate(s): return dt.date.fromisoformat(str(s)[:10])
def pdt(s):
    s = str(s).strip()
    for f in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d'):
        try: return dt.datetime.strptime(s, f)
        except ValueError: pass
    return None

def valid_star(r):
    try:
        v = int(str(r['星级']).strip())
        return 1 <= v <= 5
    except (ValueError, TypeError):
        return False

def star_int(r):
    try: return int(str(r['星级']).strip())
    except (ValueError, TypeError): return None

def review_stats(rows, t0, t1):
    sub = [r for r in rows if valid_star(r) and t0 <= pdate(r['日期']) <= t1]
    n = len(sub)
    if not n: return {'n': 0}
    neg3 = sum(1 for r in sub if star_int(r) <= 3)
    neg2 = sum(1 for r in sub if star_int(r) <= 2)
    kw = sum(1 for r in sub
             if any(k in (str(r['标题']) + ' ' + str(r['正文'])).lower() for k in KW_TASTE))
    return {'n': n, 'neg3': neg3, 'neg3_rate': round(neg3 / n, 4),
            'neg2': neg2, 'neg2_rate': round(neg2 / n, 4),
            'avg': round(sum(star_int(r) for r in sub) / n, 3),
            'star_sum': sum(star_int(r) for r in sub), 'kw': kw}

def ticket_utc(r):
    d = pdt(r['创建时间'])
    if d is None: return None
    return d - dt.timedelta(hours=CH_TZ_OFFSET.get(r['渠道'], 0))

def ticket_count(rows, t0, t1):
    n = 0
    for r in rows:
        if r['是否测试单'] == '是' or r['是否垃圾邮件'] == '是':
            continue
        u = ticket_utc(r)
        if u and t0 <= u.date() <= t1:
            n += 1
    return n

def order_stats(rows, t0, t1):
    sub = [r for r in rows if pdt(r['下单时间']) and t0 <= pdt(r['下单时间']).date() <= t1]
    units = sum(r['件数'] for r in sub)
    gmv_cny = sum(cny(r['订单金额'], r['币种']) for r in sub)
    return {'n': len(sub), 'units': units, 'gmv_cny': round(gmv_cny)}

def return_stats(rows, t0, t1):
    sub = [r for r in rows if pdate(r['申请日期']) and t0 <= pdate(r['申请日期']) <= t1]
    ret_orders = {r['订单号'] for r in sub if r['类型'] == '退货退款' and r['状态'] != '已拒绝'}
    swap_orders = {r['订单号'] for r in sub if r['类型'] == '换货' and r['状态'] != '已拒绝'}
    rf_orders = {r['订单号'] for r in sub if r['类型'] == '仅退款'}
    ret_units = sum(r['件数'] for r in sub if r['类型'] == '退货退款' and r['状态'] != '已拒绝')
    taste_reason = sum(1 for r in sub if r['原因码'] == REASON_TASTE)
    done_cny = sum(cny(r['实际退款金额'], r['币种']) for r in sub if r['状态'] == '已完成')
    pend_cny = sum(cny(r['实际退款金额'], r['币种']) for r in sub if r['状态'] == '审核中')
    return {'rows': len(sub), 'ret_orders': len(ret_orders), 'ret_units': ret_units,
            'swap_orders': len(swap_orders), 'rf_orders': len(rf_orders),
            'taste_reason': taste_reason, 'refund_done_cny': round(done_cny),
            'refund_pend_cny': round(pend_cny)}

def nps_stats(rows, t0, t1):
    sub = []
    for r in rows:
        if r['是否重复提交'] == '是' or r['是否无效样本'] == '是':
            continue
        try:
            s = int(str(r['评分']).strip())
        except (ValueError, TypeError):
            continue
        if not (0 <= s <= 10):
            continue
        if t0 <= pdate(r['调查日期']) <= t1:
            sub.append(s)
    n = len(sub)
    if not n: return {'n': 0}
    pro = sum(1 for s in sub if s >= 9)
    det = sum(1 for s in sub if s <= 6)
    return {'n': n, 'pro': pro, 'det': det,
            'det_rate': round(det / n, 4), 'nps': round((pro - det) / n * 100, 1)}

def comp_stats(rows, t0, t1):
    sub = [r for r in rows if t0 <= pdate(r['补偿日期']) <= t1]
    return {'n': len(sub), 'cny': round(sum(cny(r['金额'], r['币种']) for r in sub))}

def group_rows(rows, skus):
    return [r for r in rows if r['SKU'] in skus]

stats = {'windows': {'base': W_BASE[0].isoformat() + '~' + W_BASE[1].isoformat(),
                     'event': W_EV[0].isoformat() + '~' + W_EV[1].isoformat(),
                     'early': W_EARLY[0].isoformat() + '~' + W_EARLY[1].isoformat(),
                     'late': W_LATE[0].isoformat() + '~' + W_LATE[1].isoformat(),
                     'tail': W_TAIL[0].isoformat() + '~' + W_TAIL[1].isoformat(),
                     'days_base': DAYS_BASE, 'days_ev': DAYS_EV,
                     'days_early': DAYS_EARLY, 'days_late': DAYS_LATE, 'days_tail': DAYS_TAIL,
                     'event_start': EVENT_START.isoformat()},
          'fx': {'EUR': 7.80, 'CNY': 1.0}, 'target': TARGET, 'control': list(CTRL)}

WINS = {'pre': W_BASE, 'post': W_EV, 'early': W_EARLY, 'late': W_LATE}
for gname, skus in [('nb', (TARGET,)), ('ctrl', CTRL)]:
    rv = group_rows(reviews, skus); tk = group_rows(tickets, skus)
    od = group_rows(orders, skus); rt = group_rows(returns, skus)
    nps = group_rows(nps_rows, skus); cp = group_rows(comp_rows, skus)
    taste_tk = [t for t in tk if t['问题分类_标签'] in TASTE_LABELS]
    d = {'reviews': {}, 'tickets': {}, 'taste_tickets': {}, 'orders': {}, 'returns': {}, 'nps': {}, 'comp': {}}
    for pn, win in WINS.items():
        d['reviews'][pn] = review_stats(rv, *win)
        d['orders'][pn] = order_stats(od, *win)
        d['returns'][pn] = return_stats(rt, *win)
        d['nps'][pn] = nps_stats(nps, *win)
        d['comp'][pn] = comp_stats(cp, *win)
        d['tickets'][pn] = ticket_count(tk, *win)
        d['taste_tickets'][pn] = ticket_count(taste_tk, *win)
    stats[gname] = d

# 口感标签工单全SKU合计（用于占比）
for pn, win in [('pre', W_BASE), ('post', W_EV)]:
    stats['taste_tickets_total'] = stats.get('taste_tickets_total', {})
    stats['taste_tickets_total'][pn] = ticket_count(
        [t for t in tickets if t['问题分类_标签'] in TASTE_LABELS], *win)

# ---- 派生指标 ----
def g(group, pn, key, sub=None):
    d = stats[group]
    if sub:
        return d[key][pn][sub]
    return d[key][pn]

DER = {}
# 超额恶化（pct点 / 倍数）
nb_pre_r, nb_post_r = stats['nb']['reviews']['pre'], stats['nb']['reviews']['post']
ct_pre_r, ct_post_r = stats['ctrl']['reviews']['pre'], stats['ctrl']['reviews']['post']
DER['neg3_excess'] = round((nb_post_r['neg3_rate'] - nb_pre_r['neg3_rate'])
                           - (ct_post_r['neg3_rate'] - ct_pre_r['neg3_rate']), 4)
DER['neg2_excess'] = round((nb_post_r['neg2_rate'] - nb_pre_r['neg2_rate'])
                           - (ct_post_r['neg2_rate'] - ct_pre_r['neg2_rate']), 4)
DER['kw_mult'] = round((nb_post_r['kw'] / DAYS_EV) / max(1e-9, nb_pre_r['kw'] / DAYS_BASE), 2)
DER['kw_daily_pre'] = round(nb_pre_r['kw'] / DAYS_BASE, 3)
DER['kw_daily_post'] = round(nb_post_r['kw'] / DAYS_EV, 3)
DER['tk_daily_mult'] = round((stats['nb']['tickets']['post'] / DAYS_EV)
                             / max(1e-9, stats['nb']['tickets']['pre'] / DAYS_BASE), 2)
DER['taste_share_pre'] = round(stats['nb']['taste_tickets']['pre']
                               / max(1, stats['taste_tickets_total']['pre']), 4)
DER['taste_share_post'] = round(stats['nb']['taste_tickets']['post']
                                / max(1, stats['taste_tickets_total']['post']), 4)
DER['taste_share_delta'] = round(DER['taste_share_post'] - DER['taste_share_pre'], 4)
nb_u_pre = stats['nb']['orders']['pre']['units']; nb_u_post = stats['nb']['orders']['post']['units']
ct_u_pre = stats['ctrl']['orders']['pre']['units']; ct_u_post = stats['ctrl']['orders']['post']['units']
nb_g = nb_u_post / DAYS_EV / max(1e-9, nb_u_pre / DAYS_BASE) - 1
ct_g = ct_u_post / DAYS_EV / max(1e-9, ct_u_pre / DAYS_BASE) - 1
DER['units_growth_nb'] = round(nb_g, 4)
DER['units_growth_ctrl'] = round(ct_g, 4)
DER['units_growth_diff'] = round(nb_g - ct_g, 4)
# 退货率（分母=同期下单订单数）
nb_ret_pre = stats['nb']['returns']['pre']; nb_ret_post = stats['nb']['returns']['post']
ct_ret_pre = stats['ctrl']['returns']['pre']; ct_ret_post = stats['ctrl']['returns']['post']
nb_o_pre_n = stats['nb']['orders']['pre']['n']; nb_o_post_n = stats['nb']['orders']['post']['n']
ct_o_pre_n = stats['ctrl']['orders']['pre']['n']; ct_o_post_n = stats['ctrl']['orders']['post']['n']
nb_rr_pre = nb_ret_pre['ret_orders'] / max(1, nb_o_pre_n)
nb_rr_post = nb_ret_post['ret_orders'] / max(1, nb_o_post_n)
ct_rr_pre = ct_ret_pre['ret_orders'] / max(1, ct_o_pre_n)
ct_rr_post = ct_ret_post['ret_orders'] / max(1, ct_o_post_n)
DER['ret_rate_pre'] = round(nb_rr_pre, 4)
DER['ret_rate_post'] = round(nb_rr_post, 4)
DER['ret_rate_mult'] = round(nb_rr_post / max(1e-9, nb_rr_pre), 2)
DER['ret_rate_ctrl_pre'] = round(ct_rr_pre, 4)
DER['ret_rate_ctrl_post'] = round(ct_rr_post, 4)
DER['refund_mult'] = round(nb_ret_post['refund_done_cny']
                           / max(1, nb_ret_pre['refund_done_cny']), 2)
# NPS
nb_nps_pre = stats['nb']['nps']['pre']; nb_nps_post = stats['nb']['nps']['post']
ct_nps_pre = stats['ctrl']['nps']['pre']; ct_nps_post = stats['ctrl']['nps']['post']
DER['det_excess'] = round((nb_nps_post['det_rate'] - nb_nps_pre['det_rate'])
                          - (ct_nps_post['det_rate'] - ct_nps_pre['det_rate']), 4)
# ---- 货币化损失（附件02口径）----
MON = {}
MON['m1_refund_done_cny'] = nb_ret_post['refund_done_cny']
MON['m1_note'] = '事件期已完成退款折CNY（退货退款+仅退款，状态=已完成）'
unit_cost = SKUS[TARGET]['cost_eur'] + SKUS[TARGET]['freight_eur']
MON['m2_writeoff_cny'] = round(nb_ret_post['ret_units'] * unit_cost * FX['EUR'])
MON['m2_note'] = f'退货退款件数{nb_ret_post["ret_units"]}×（采购{SKUS[TARGET]["cost_eur"]}+头程{SKUS[TARGET]["freight_eur"]}）EUR×7.80'
MON['m3_comp_cny'] = stats['nb']['comp']['post']['cny']
MON['m3_note'] = '事件期客服补偿折CNY（全部补偿类型）'
# M4 GMV下滑：反事实预期件数 = 基线日均件数×28×(1+对照组增幅)
expected_units = nb_u_pre / DAYS_BASE * DAYS_EV * (1 + ct_g)
gap_units = max(0.0, expected_units - nb_u_post)
price_cny = SKUS[TARGET]['price_eur'] * FX['EUR']
MON['m4_gap_units'] = round(gap_units, 1)
MON['m4_expected_units'] = round(expected_units, 1)
MON['m4_actual_units'] = nb_u_post
MON['m4_gmv_loss_cny'] = round(gap_units * price_cny)
MON['m4_note'] = (f'反事实预期{expected_units:.0f}件-实际{nb_u_post}件={gap_units:.0f}件×'
                  f'€{SKUS[TARGET]["price_eur"]}×7.80（GMV口径）')
# M5 NPS声誉敞口：超额detractor占比×事件期订单数×客单价×复购流失假设15%
excess_det = DER['det_excess']
MON['m5_excess_det'] = excess_det
MON['m5_exposure_cny'] = round(max(0.0, excess_det) * nb_o_post_n * price_cny * 0.15)
MON['m5_note'] = (f'超额detractor占比{excess_det*100:.1f}%×事件期订单{nb_o_post_n}单×'
                  f'€{SKUS[TARGET]["price_eur"]}×7.80×复购流失假设15%（敞口估算）')
MON['total_realized_cny'] = round(MON['m1_refund_done_cny'] + MON['m2_writeoff_cny']
                                  + MON['m3_comp_cny'] + MON['m4_gmv_loss_cny'])
MON['total_with_exposure_cny'] = round(MON['total_realized_cny'] + MON['m5_exposure_cny'])

# ---- 分级 S-01~S-10（阈值为附件02政策常量，机械判定）----
def grade(metric, p0, p1, higher_worse=True):
    if higher_worse:
        if metric >= p0: return 'P0'
        if metric >= p1: return 'P1'
        return '正常'
    # lower is worse handled by caller passing negated metric
    raise ValueError

GRADE = {}
GRADE['S-01'] = {'name': '差评率超额恶化(pct点)', 'value': round(DER['neg3_excess'] * 100, 2),
                 'rule': '≥10pct→P0；≥5pct→P1；else正常',
                 'level': grade(DER['neg3_excess'] * 100, 10, 5)}
GRADE['S-02'] = {'name': '低星率超额恶化(pct点)', 'value': round(DER['neg2_excess'] * 100, 2),
                 'rule': '≥15pct→P0；≥8pct→P1；else正常',
                 'level': grade(DER['neg2_excess'] * 100, 15, 8)}
GRADE['S-03'] = {'name': '口感专项评论日均倍数', 'value': DER['kw_mult'],
                 'rule': '>3x→P0；>2x→P1；else正常',
                 'level': 'P0' if DER['kw_mult'] > 3 else ('P1' if DER['kw_mult'] > 2 else '正常')}
GRADE['S-04'] = {'name': 'SKU工单日均倍数', 'value': DER['tk_daily_mult'],
                 'rule': '>2x→P0；>1.5x→P1；else正常',
                 'level': 'P0' if DER['tk_daily_mult'] > 2 else ('P1' if DER['tk_daily_mult'] > 1.5 else '正常')}
GRADE['S-05'] = {'name': '口感标签工单占比变化(pct点)', 'value': round(DER['taste_share_delta'] * 100, 2),
                 'rule': '≥+8pct→P0；≥+5pct→P1；else正常',
                 'level': grade(DER['taste_share_delta'] * 100, 8, 5)}
GRADE['S-06'] = {'name': '件数日均增幅差(F-对照)', 'value': round(DER['units_growth_diff'] * 100, 2),
                 'rule': '≤-20pct→P0；≤-10pct→P1；else正常',
                 'level': 'P0' if DER['units_growth_diff'] <= -0.20 else ('P1' if DER['units_growth_diff'] <= -0.10 else '正常')}
GRADE['S-07'] = {'name': '退货率倍数', 'value': DER['ret_rate_mult'],
                 'rule': '>3x→P0；>2x→P1；else正常',
                 'level': 'P0' if DER['ret_rate_mult'] > 3 else ('P1' if DER['ret_rate_mult'] > 2 else '正常')}
GRADE['S-08'] = {'name': '已完成退款金额倍数', 'value': DER['refund_mult'],
                 'rule': '>4x→P0；>2x→P1；else正常',
                 'level': 'P0' if DER['refund_mult'] > 4 else ('P1' if DER['refund_mult'] > 2 else '正常')}
GRADE['S-09'] = {'name': 'NPS贬损占比超额恶化(pct点)', 'value': round(DER['det_excess'] * 100, 2),
                 'rule': '≥20pct→P0；≥10pct→P1；else正常',
                 'level': grade(DER['det_excess'] * 100, 20, 10)}
n_p0 = sum(1 for g in GRADE.values() if g['level'] == 'P0')
n_p1 = sum(1 for g in GRADE.values() if g['level'] == 'P1')
GRADE['S-10'] = {'name': '综合定级（P0项数）', 'value': n_p0,
                 'rule': 'P0项≥3→P0级事件；P0项1-2→P1级事件；else正常',
                 'level': 'P0级事件' if n_p0 >= 3 else ('P1级事件' if n_p0 >= 1 else '正常')}
stats['derived'] = DER
stats['monetization'] = MON
stats['grading'] = GRADE
stats['counts'] = {
    'orders_total': len(orders),
    'reviews_total': len(reviews), 'tickets_total': len(tickets),
    'returns_total': len(returns), 'nps_total': len(nps_rows), 'comp_total': len(comp_rows),
    'nb_orders_pre': stats['nb']['orders']['pre']['n'],
    'nb_orders_post': stats['nb']['orders']['post']['n'],
    'ctrl_orders_pre': stats['ctrl']['orders']['pre']['n'],
    'ctrl_orders_post': stats['ctrl']['orders']['post']['n'],
}
json.dump(stats, open(f'{TMP}/stats.json', 'w'), ensure_ascii=False, indent=1)
print(json.dumps({'derived': DER, 'monetization': MON,
                  'grading_levels': {k: v['level'] for k, v in GRADE.items()},
                  'counts': stats['counts']}, ensure_ascii=False, indent=1))

# ============================================================
# 8) 附件01 事件概况与数据窗口
# ============================================================
EVENT_ROWS = [
    ('事件编号', 'EV-2026-0209-FF1102'),
    ('事件名称', 'FF-1102 混合谷物米粉「夹生/颗粒硬」体验问题事件'),
    ('事件定性', '体验问题事件（商品与供应链中心 2026-02-09 定性；非安全事件、不触发召回）'),
    ('涉及商品', 'FF-1102 棉朵BloomBaby 混合谷物米粉（3段）300g（辅食米粉类目）'),
    ('涉及渠道', 'Amazon EU（欧洲统一站，EUR结算）+ Shopify独立站（EU，EUR/CNY结算）'),
    ('投诉聚焦', '冲调后米粉「夹生/颗粒硬/嚼不烂/颗粒感重」，2026-02-09 起在 Amazon EU 与独立站评论、工单、退货中集中出现'),
    ('定性依据', '①评论口碑恶化且对照组稳定；②客服口感类工单激增；③退货原因码「口感异常-夹生/颗粒硬」占比跃升；④NPS贬损占比显著上升；⑤对照组三款同品类米粉SKU同期无同类聚集'),
    ('对照组', '同品类未受影响 SKU：FF-1101 原味米粉 / FF-1103 有机米粉 / FF-1104 藜麦米粉（合计口径）'),
    ('统计基准日', '2026-03-22（事件期结束后第一个完整周日；尾期数据截至 2026-03-29）'),
]
M_ROWS = [
    ('M-001', '基线期', '2026-01-12 ~ 2026-02-08', '28天（4个自然周，周一至周日）', '事件前对照窗口'),
    ('M-002', '事件期', '2026-02-09 ~ 2026-03-08', '28天（4个自然周）', '事件起点=投诉显著抬升+中心定性日'),
    ('M-003', '事件早期', '2026-02-09 ~ 02-22', '14天', '事件期前半，用于峰值判定'),
    ('M-004', '事件延续期', '2026-02-23 ~ 03-08', '14天', '事件期后半，用于回落判定'),
    ('M-005', '观察尾期', '2026-03-09 ~ 03-22', '14天（退货/补偿口径延至03-29）', '仅观察不计入主对比，用于滞后高峰提示'),
    ('M-006', '有效评论', '星级为1-5整数的评论', '剔除星级0/6/非整数/空值', '评论指标分母'),
    ('M-007', '口感专项评论', '标题+正文（小写）命中口感关键词组', '关键词组见「口径说明」', '宽口径文本匹配'),
    ('M-008', '口感标签工单', '问题分类_标签 ∈ {口感异常,夹生未熟,颗粒发硬,吞咽困难,糊口感}', '标签组见「口径说明」', '工单问题维度'),
    ('M-009', '有效工单', '剔除「是否测试单=是」「是否垃圾邮件=是」', '创建时间为渠道本地时间，须换算UTC', '客服负荷分母'),
    ('M-010', '退货率', '退货退款去重订单数 ÷ 同期下单订单数', '类型=退货退款且状态≠已拒绝；按订单号去重；分母=下单订单数', '申请日期口径，存在滞后'),
    ('M-011', '退款金额折CNY', '实际退款金额 × 币种汇率', 'EUR×7.80、CNY×1.00；仅状态=已完成计入已实现', '审核中为或有项单列'),
    ('M-012', 'NPS有效样本', '评分0-10整数且非重复提交、非无效样本', 'NPS=(9-10分占比−0-6分占比)×100', '按SKU×窗口统计'),
    ('M-013', '日均归一', '期内总量 ÷ 窗口天数', '基线/事件期均28天，早期/延续期14天', '两窗口天数相同，日均=总量/28'),
    ('M-014', '反事实对照', '对照组=FF-1101+FF-1103+FF-1104合计', '同渠道同窗口同期变化', '超额恶化=目标变化−对照组变化'),
]
SKU_ROWS = [
    ('FF-1102', SKUS['FF-1102']['name'], '辅食米粉', '€12.90', '€3.50', '€0.70', '目标SKU（事件）'),
    ('FF-1101', SKUS['FF-1101']['name'], '辅食米粉', '€11.90', '€3.20', '€0.60', '对照组'),
    ('FF-1103', SKUS['FF-1103']['name'], '辅食米粉', '€14.50', '€4.30', '€0.80', '对照组'),
    ('FF-1104', SKUS['FF-1104']['name'], '辅食米粉', '€13.90', '€3.90', '€0.70', '对照组'),
]
CH_ROWS = [
    ('Amazon EU', '欧洲统一站（DE/FR/IT/ES/NL/BE）', 'EUR', 'CET=UTC+1（工单本地时间）', '0.60'),
    ('Shopify独立站', '独立站EU（DE/FR/UK/IT/ES/NL/BE/AT）', 'EUR 72% / CNY 28%', 'UTC（工单本地时间）', '0.40'),
]
wb = Workbook()
ws = wb.active; ws.title = '事件概况'
write_title(ws, '棉朵BloomBaby · FF-1102「夹生/颗粒硬」体验问题事件概况（EV-2026-0209-FF1102）', 2)
ws.append(['项目', '内容']); style_header(ws, 2, 2)
for a, b in EVENT_ROWS: ws.append([a, b])
autowidth(ws, [16, 110]); wrap_all(ws, 3)
ws2 = wb.create_sheet('数据窗口与口径')
write_title(ws2, '统计窗口与指标口径（M-001~M-014）', 5)
ws2.append(['编号', '口径项', '定义/取值', '说明', '用途']); style_header(ws2, 2, 5)
for r in M_ROWS: ws2.append(list(r))
autowidth(ws2, [8, 16, 40, 44, 16]); wrap_all(ws2, 3)
ws3 = wb.create_sheet('SKU与渠道口径')
write_title(ws3, 'SKU主数据与渠道币种口径', 7)
ws3.append(['SKU', '商品名称', '品类', '标价', '采购成本', '头程成本', '角色']); style_header(ws3, 2, 7)
for r in SKU_ROWS: ws3.append(list(r))
ws3.append([])
ws3.append(['渠道', '覆盖国家', '结算币种', '工单时区', '订单占比']); style_header(ws3, ws3.max_row, 5)
for r in CH_ROWS: ws3.append(list(r))
autowidth(ws3, [10, 40, 10, 14, 22, 40, 12]); wrap_all(ws3, 3)
ws4 = wb.create_sheet('口径说明')
write_title(ws4, '关键词组与数据噪声口径', 2)
ws4.append(['说明项', '内容']); style_header(ws4, 2, 2)
for a, b in [
    ('口感专项评论关键词组（M-007）', '匹配标题+正文（统一小写）：' + ' / '.join(KW_TASTE)),
    ('口感标签工单标签组（M-008）', '问题分类_标签 ∈ {' + '、'.join(sorted(TASTE_LABELS)) + '}'),
    ('退货原因码', '口感异常-夹生/颗粒硬 为事件直接证据码；其余：物流破损/规格不符/主观不喜欢/过敏不适/其他'),
    ('数据噪声', '评论含约2%无效星级（0/6/非整数）；工单含约1.5%测试单+1.2%垃圾邮件；NPS含约1.2%重复+0.8%无效样本；退货含已拒绝状态；窗口外日期记录为滞后/前置噪声不计入指标'),
    ('时区口径', '工单「创建时间」为渠道本地时间：Amazon EU=CET(UTC+1)、Shopify独立站=UTC；统计窗口按UTC日期归一，边界工单可能因此移位'),
    ('币种口径', 'Amazon EU订单/退款全EUR；Shopify独立站订单EUR 72%/CNY 28%（跨境支付）；折CNY汇率 EUR×7.80、CNY×1.00'),
    ('与参考事件区隔', '本事件为辅食米粉（FF-1102）2026Q1 Amazon EU/独立站体验问题；与纸尿裤NB-DB02 2025Q4美区渗漏事件在品类、站点、期间均不同，二者不构成同一事件'),
]: ws4.append([a, b])
autowidth(ws4, [30, 110]); wrap_all(ws4, 3)
wb.save(f'{ATT}/附件01_事件概况与数据窗口.xlsx')
print('att01 done')

# ============================================================
# 附件02 影响评估模型与阈值
# ============================================================
wb = Workbook()
ws = wb.active; ws.title = '分级阈值'
write_title(ws, '棉朵BloomBaby · 体验问题影响分级阈值（S-01~S-10）', 6)
ws.append(['规则编号', '指标', '计算口径', 'P0阈值', 'P1阈值', '判定说明']); style_header(ws, 2, 6)
for r in [
    ('S-01', '差评率超额恶化（pct点）', '(FF-1102事件期差评率−基线差评率)−(对照组同期差评率变化)', '≥+10pct', '≥+5pct', '超额恶化=目标变化−对照组变化，剥离大盘因素'),
    ('S-02', '低星率超额恶化（pct点）', '同S-01口径，低星=≤2星', '≥+15pct', '≥+8pct', '同上'),
    ('S-03', '口感专项评论日均倍数', '(事件期口感评论数/28)÷(基线期口感评论数/28)', '>3x', '>2x', '关键词组见附件01 M-007'),
    ('S-04', 'SKU关联工单日均倍数', '(事件期FF-1102有效工单/28)÷(基线期/28)', '>2x', '>1.5x', '剔除测试/垃圾单，UTC归一'),
    ('S-05', '口感标签工单占比变化（pct点）', 'FF-1102口感标签工单÷口感标签工单全SKU合计，事件期−基线期', '≥+8pct', '≥+5pct', '衡量问题向目标SKU集中度'),
    ('S-06', '件数日均增幅差（pct点）', 'FF-1102件数日均增幅%−对照组件数日均增幅%', '≤-20pct', '≤-10pct', '负值=相对对照组需求受损；正值不判负面'),
    ('S-07', '退货率倍数', '(退货退款去重订单/下单订单)事件期÷基线期', '>3x', '>2x', '分母=下单订单数，申请日期口径'),
    ('S-08', '已完成退款金额倍数', '事件期已完成退款折CNY÷基线期', '>4x', '>2x', '仅状态=已完成，EUR×7.80折算'),
    ('S-09', 'NPS贬损占比超额恶化（pct点）', '(FF-1102事件期贬损率−基线贬损率)−(对照组同期贬损率变化)', '≥+20pct', '≥+10pct', '贬损=评分0-6分占比'),
    ('S-10', '综合定级', 'P0项数=COUNTIF(S-01~S-09判定,"P0")', 'P0项≥3→P0级事件', 'P0项1-2→P1级事件', '机械汇总，不自创标准'),
]: ws.append(list(r))
autowidth(ws, [8, 26, 52, 14, 14, 40]); wrap_all(ws, 3)
ws2 = wb.create_sheet('货币化模型')
write_title(ws2, '货币化损失测算口径（M-01~M-05）', 4)
ws2.append(['编号', '损失项', '公式/口径', '说明']); style_header(ws2, 2, 4)
for r in [
    ('M-01', '已实现退款损失', '事件期「实际退款金额」状态=已完成，按币种×汇率折CNY合计', '退货退款+仅退款两类；EUR×7.80、CNY×1.00；不含审核中或有项'),
    ('M-02', '退货成本核销估算', '事件期退货退款件数 ×（采购成本+头程）EUR × 7.80', 'FF-1102单位成本=€3.50+€0.70=€4.20；按件数口径，假设全量核销'),
    ('M-03', '客服补偿成本', '事件期补偿记录金额按币种×汇率折CNY合计', '含退款补偿/优惠券补偿/换货补差/物流补偿'),
    ('M-04', 'GMV下滑损失估算', 'max(0, 反事实预期件数−实际件数) × 标价€12.90 × 7.80', '反事实预期=FF-1102基线日均件数×28×(1+对照组件数增幅)；GMV口径非毛利'),
    ('M-05', 'NPS声誉敞口估算', 'max(0,超额贬损占比) × 事件期订单数 × €12.90×7.80 × 复购流失率15%', '敞口估算非已实现损失；复购流失率15%为保守假设，单列不计入已实现合计'),
    ('FX', '汇率表', 'EUR/CNY=7.80；CNY/CNY=1.00', '2026Q1适用汇率锚（与品牌宇宙一致）'),
    ('COST', '成本口径', 'FF-1102采购€3.50/件+头程€0.70/件', '核销估算专用；零售价不作成本'),
]: ws2.append(list(r))
autowidth(ws2, [8, 20, 80, 50]); wrap_all(ws2, 3)
ws3 = wb.create_sheet('口径说明')
write_title(ws3, '测算假设与边界', 2)
ws3.append(['说明项', '内容']); style_header(ws3, 2, 2)
for a, b in [
    ('已实现 vs 或有', '已实现=M-01已完成退款+M-02核销估算+M-03补偿+M-04 GMV下滑；审核中退款为或有项单列不计入；M-05为声誉敞口估算单列'),
    ('滞后说明', '退货按申请日期过滤，事件期退货率为下限（延续/尾期仍有高峰）；NPS与评论同理存在滞后'),
    ('反事实假设', '对照组增幅代表「无事件」反事实趋势；若对照组自身受大盘/季节影响已由差值法剥离'),
    ('GMV口径', 'M-04为GMV口径（标价×件数），未扣除平台佣金/物流/毛利，属损失上限估计'),
    ('NPS敞口假设', '复购流失率15%为行业保守假设；敞口=超额贬损客户的预期复购价值，非会计损失'),
    ('分级执行', 'S-01~S-09阈值为政策常量机械执行；「超额恶化」一律先做对照组剥离，不得用绝对变化直接判级'),
]: ws3.append([a, b])
autowidth(ws3, [18, 110]); wrap_all(ws3, 3)
wb.save(f'{ATT}/附件02_影响评估模型与阈值.xlsx')
print('att02 done')

# ============================================================
# 附件03 商品评论与NPS调研明细（write_only）
# ============================================================
RCOLS = ['评论ID', 'SKU', '商品名称', '品类', '渠道', '国家', '星级', '标题', '正文',
         '有用数', '日期', '已验证购买', '关联订单号']
wb = Workbook(write_only=True)
for sheet_name, rows in [
    ('FF-1102评论', [r for r in reviews if r['SKU'] == TARGET]),
    ('对照组评论', [r for r in reviews if r['SKU'] in CTRL]),
]:
    ws = wb.create_sheet(sheet_name)
    ws.append([f'棉朵BloomBaby · {sheet_name} · 附件03 商品评论明细（2026-01-05~03-22）'])
    ws.append(RCOLS)
    for r in sorted(rows, key=lambda r: (r['日期'], r['评论ID'])):
        ws.append([r[c] for c in RCOLS])
    ws.append([])
    ws.append(['说明', '星级为平台原始字段（1-5整数；0/6/非整数/空值为无效样本不计入指标）。日期为评论发布日期，窗口划分见附件01 M-001~M-005。'])
ws = wb.create_sheet('NPS调研样本')
ws.append(['棉朵BloomBaby · NPS调研样本 · 附件03（调查日期2026-01-12~03-22，含尾期噪声）'])
ws.append(['样本ID', '渠道', 'SKU', '品类', '调查日期', '评分', '是否重复提交', '是否无效样本', '来源', '开放反馈'])
for r in nps_rows:
    ws.append([r['样本ID'], r['渠道'], r['SKU'], r['品类'], r['调查日期'], r['评分'],
               r['是否重复提交'], r['是否无效样本'], r['来源'], r['开放反馈']])
ws.append([])
ws.append(['说明', '评分0-10整数；NPS=(9-10分占比−0-6分占比)×100；剔除重复提交/无效样本后按SKU×窗口统计（附件01 M-012）。'])
wb.save(f'{ATT}/附件03_商品评论与NPS调研明细.xlsx')
print('att03 done')

# ============================================================
# 附件04 客服工单明细（write_only）
# ============================================================
TCOLS = ['工单号', '渠道', '创建时间', '问题分类_标签', '问题描述', 'SKU', '商品品类',
         '优先级', '状态', '来源', '是否测试单', '是否垃圾邮件']
wb = Workbook(write_only=True)
ws = wb.create_sheet('FF-1102工单')
ws.append(['棉朵BloomBaby · FF-1102客服工单明细 · 附件04（2026-01-12~03-22）'])
ws.append(TCOLS)
for r in [t for t in tickets if t['SKU'] == TARGET]:
    ws.append([r[c] for c in TCOLS])
ws.append([])
ws.append(['说明', '创建时间为渠道本地时间：Amazon EU=CET(UTC+1)、Shopify独立站=UTC；统计须换算UTC（附件01 M-009）。有效工单剔除测试单/垃圾邮件。'])
ws = wb.create_sheet('口感标签工单')
ws.append(['棉朵BloomBaby · 口感标签工单明细（全SKU）· 附件04（2026-01-12~03-22）'])
ws.append(TCOLS)
for r in [t for t in tickets if t['问题分类_标签'] in TASTE_LABELS]:
    ws.append([r[c] for c in TCOLS])
ws.append([])
ws.append(['说明', '本表为「问题分类_标签」∈口感标签组（口感异常/夹生未熟/颗粒发硬/吞咽困难/糊口感）的全部工单，含四个SKU，用于专项趋势与SKU占比分析（附件01 M-008）。时区/有效性口径同上。'])
wb.save(f'{ATT}/附件04_客服工单明细.xlsx')
print('att04 done')

# ============================================================
# 附件05 订单销售退货与补偿明细（write_only）
# ============================================================
OCOLS = ['订单号', '下单时间', '渠道', '国家', '品类', 'SKU', '商品名称', '件数',
         '订单金额', '币种', '履约状态', '签收异常类型', '妥投时间']
wb = Workbook(write_only=True)
ws = wb.create_sheet('FF-1102订单')
ws.append(['棉朵BloomBaby · FF-1102订单销售明细 · 附件05（下单时间2026-01-12~03-22，UTC）'])
ws.append(OCOLS)
for r in [o for o in orders if o['SKU'] == TARGET]:
    ws.append([r[c] for c in OCOLS])
ws.append([])
ws.append(['说明', '下单时间为UTC；订单金额为交易币种金额（EUR或CNY）；件数为订单件数；履约状态∈{已妥投,运输中,已取消,签收异常}。'])
ws = wb.create_sheet('对照组订单')
ws.append(['棉朵BloomBaby · 对照组订单明细（FF-1101/FF-1103/FF-1104）· 附件05'])
ws.append(OCOLS)
for r in [o for o in orders if o['SKU'] in CTRL]:
    ws.append([r[c] for c in OCOLS])
ws.append([])
ws.append(['说明', '对照组订单用于反事实：对比事件前后件数日均增幅，剔除大盘/季节因素（附件01 M-014）。'])
RC = ['退货单号', '订单号', 'SKU', '品类', '渠道', '国家', '币种', '类型', '原因码',
      '申请日期', '件数', '申请退款金额', '实际退款金额', '状态']
ws = wb.create_sheet('FF-1102退货')
ws.append(['棉朵BloomBaby · FF-1102退货退款明细 · 附件05（申请日期2026-01-12~03-29）'])
ws.append(RC)
for r in [x for x in returns if x['SKU'] == TARGET]:
    ws.append([r[c] for c in RC])
ws.append([])
ws.append(['说明', '申请日期为退货/退款申请创建日期；类型∈{退货退款,换货,仅退款}；同一订单号可能多条记录，退货率按订单号去重；原因码「口感异常-夹生/颗粒硬」为事件直接证据；实际退款金额为交易币种，币种见「币种」列；状态∈{审核中,已完成,已拒绝}。'])
ws = wb.create_sheet('对照组退货')
ws.append(['棉朵BloomBaby · 对照组退货退款明细（FF-1101/FF-1103/FF-1104）· 附件05'])
ws.append(RC)
for r in [x for x in returns if x['SKU'] in CTRL]:
    ws.append([r[c] for c in RC])
ws.append([])
ws.append(['说明', '对照组退货用于反事实：对比事件前后退货率/退款金额变化。'])
ws = wb.create_sheet('补偿记录')
ws.append(['棉朵BloomBaby · 客服补偿记录 · 附件05（补偿日期2026-01-12~03-29）'])
ws.append(['补偿单号', 'SKU', '品类', '渠道', '补偿日期', '补偿类型', '金额', '币种', '原因说明'])
for r in comp_rows:
    ws.append([r['补偿单号'], r['SKU'], r['品类'], r['渠道'], r['补偿日期'],
               r['补偿类型'], r['金额'], r['币种'], r['原因说明']])
ws.append([])
ws.append(['说明', '补偿类型∈{退款补偿,优惠券补偿,换货补差,物流补偿}；金额为交易币种，折CNY按EUR×7.80/CNY×1.00（附件02 M-03）。'])
wb.save(f'{ATT}/附件05_订单销售退货与补偿明细.xlsx')
print('att05 done')

# ============================================================
# 9) 交付物《FF-1102夹生颗粒硬问题客户体验影响评估报告.xlsx》
#    多Sheet + 真实Excel公式（SUM/IF/MAX/COUNTIF），公式带缓存值
# ============================================================
FORMULA_CACHE = {}

def put(ws, r, c, v):
    """写单元格；v=(formula, cached) 时写公式并登记缓存值"""
    cell = ws.cell(row=r, column=c)
    if isinstance(v, tuple) and isinstance(v[0], str) and v[0].startswith('='):
        cell.value = v[0]
        FORMULA_CACHE.setdefault(ws.title, {})[f'{get_column_letter(c)}{r}'] = v[1]
    else:
        cell.value = v

def put_row(ws, r, vals, fmts=None):
    for i, v in enumerate(vals, 1):
        put(ws, r, i, v)
        if fmts and i in fmts:
            ws.cell(row=r, column=i).number_format = fmts[i]

def sec(ws, r, text, ncol):
    ws.cell(row=r, column=1, value=text).font = SECT_FONT
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)

BASE_SHEET = '指标计算底表'
# 底表行序：nb pre/post/early/late = 3/4/5/6；ctrl = 7/8/9/10
ROWS = [('FF-1102', 'pre'), ('FF-1102', 'post'), ('FF-1102', 'early'), ('FF-1102', 'late'),
        ('对照组', 'pre'), ('对照组', 'post'), ('对照组', 'early'), ('对照组', 'late')]
ROW_NO = {k: i + 3 for i, k in enumerate(ROWS)}
GKEY = {'FF-1102': 'nb', '对照组': 'ctrl'}
WDAYS = {'pre': DAYS_BASE, 'post': DAYS_EV, 'early': DAYS_EARLY, 'late': DAYS_LATE}

def bs(g, pn, key, sub=''):
    d = stats[GKEY[g]][key][pn]
    return d[sub] if sub else d

def fnum(x, nd=2):
    return round(float(x), nd)

# ---------- Sheet1 指标计算底表 ----------
wb = Workbook()
ws = wb.active; ws.title = BASE_SHEET
write_title(ws, '棉朵BloomBaby · FF-1102影响评估 · 指标计算底表（自下而上实算）', 23)
HDR = ['组', '窗口', '有效评论数', '差评数(≤3★)', '低星数(≤2★)', '星级合计', '口感评论数',
       '有效工单数', '口感标签工单数', '订单数', '件数', '退货退款订单数', '退货件数',
       '换货订单数', '仅退款订单数', '口感原因码数', '已完成退款CNY', '审核中退款CNY',
       'NPS样本数', 'NPS推广数', 'NPS贬损数', '补偿CNY', '订单GMV_CNY']
ws.append(HDR); style_header(ws, 2, len(HDR))
for i, (g, pn) in enumerate(ROWS):
    r = i + 3
    rv = bs(g, pn, 'reviews'); tk = bs(g, pn, 'tickets'); od = bs(g, pn, 'orders')
    rt = bs(g, pn, 'returns'); nps = bs(g, pn, 'nps'); cp = bs(g, pn, 'comp')
    taste_n = bs(g, pn, 'taste_tickets') if isinstance(bs(g, pn, 'taste_tickets'), int) else 0
    ws.append([g, {'pre': '基线期', 'post': '事件期', 'early': '事件早期', 'late': '事件延续期'}[pn],
               rv.get('n', 0), rv.get('neg3', 0), rv.get('neg2', 0), rv.get('star_sum', 0),
               rv.get('kw', 0), tk, taste_n, od.get('n', 0), od.get('units', 0),
               rt.get('ret_orders', 0), rt.get('ret_units', 0), rt.get('swap_orders', 0),
               rt.get('rf_orders', 0), rt.get('taste_reason', 0), rt.get('refund_done_cny', 0),
               rt.get('refund_pend_cny', 0), nps.get('n', 0), nps.get('pro', 0),
               nps.get('det', 0), cp.get('cny', 0), od.get('gmv_cny', 0)])
autowidth(ws, [9] + [10] * 22)
ws.append([])
ws.append(['口径', '窗口天数：基线/事件期=28天，早期/延续期=14天；金额单位CNY（已折算）；工单/评论/NPS为有效样本数'])

# ---------- Sheet2 证据链-评论口碑 ----------
ws = wb.create_sheet('证据链-评论口碑')
write_title(ws, '证据链① 商品评论口碑（有效评论=星级1-5整数；口径见附件01）', 10)
ws.append(['组', '窗口', '有效评论数', '差评数', '差评率', '低星数', '低星率', '平均星级', '口感评论数', '口感评论日均'])
style_header(ws, 2, 10)
RATE_F = '0.0%'; NUM1 = '0.00'
for i, (g, pn) in enumerate(ROWS):
    r = i + 3; br = ROW_NO[(g, pn)]
    days = WDAYS[pn]
    rv = bs(g, pn, 'reviews')
    n = rv.get('n', 0); neg3 = rv.get('neg3', 0); neg2 = rv.get('neg2', 0)
    ssum = rv.get('star_sum', 0); kw = rv.get('kw', 0)
    vals = [g, {'pre': '基线期', 'post': '事件期', 'early': '事件早期', 'late': '事件延续期'}[pn],
            (f"='{BASE_SHEET}'!C{br}", n), neg3, (f"=IF('{BASE_SHEET}'!C{br}=0,0,'{BASE_SHEET}'!D{br}/'{BASE_SHEET}'!C{br})", fnum(neg3 / n * 100, 4) / 100 if n else 0),
            neg2, (f"=IF('{BASE_SHEET}'!C{br}=0,0,'{BASE_SHEET}'!E{br}/'{BASE_SHEET}'!C{br})", fnum(neg2 / n * 100, 4) / 100 if n else 0),
            (f"=IF('{BASE_SHEET}'!C{br}=0,0,'{BASE_SHEET}'!F{br}/'{BASE_SHEET}'!C{br})", fnum(ssum / n, 4) if n else 0),
            kw, (f"='{BASE_SHEET}'!G{br}/{days}", fnum(kw / days, 3))]
    put_row(ws, r, vals, {5: RATE_F, 7: RATE_F, 8: '0.00', 10: '0.00'})
# 超额恶化块（数据行3-10：nb=3-6、ctrl=7-10）
r0 = 12
sec(ws, r0, '超额恶化与趋势判定（目标SKU变化 − 对照组同期变化）', 10)
put_row(ws, r0 + 1, ['指标', '计算式', '数值', '判定'])
style_header(ws, r0 + 1, 4)
comp_rows_spec = [
    ('差评率超额恶化（pct点）', "((E4-E3)-(E8-E7))*100", round(DER['neg3_excess'] * 100, 2),
     '≥10→P0；≥5→P1；else正常', '0.0'),
    ('低星率超额恶化（pct点）', "((G4-G3)-(G8-G7))*100", round(DER['neg2_excess'] * 100, 2),
     '≥15→P0；≥8→P1；else正常', '0.0'),
    ('口感评论日均倍数', "J4/J3", fnum(DER['kw_mult'], 2),
     '>3→P0；>2→P1；else正常', '0.00'),
    ('平均星级超额下降（分）', "-((H4-H3)-(H8-H7))", fnum(-((stats['nb']['reviews']['post']['avg'] - stats['nb']['reviews']['pre']['avg']) - (stats['ctrl']['reviews']['post']['avg'] - stats['ctrl']['reviews']['pre']['avg'])), 2),
     '参考项', '0.00'),
    ('事件早期vs延续期（FF-1102差评率）', "E5", stats['nb']['reviews']['early']['neg3_rate'],
     '早期峰值→延续回落趋势', RATE_F),
]
for i, (name, formula, val, judge, fmt) in enumerate(comp_rows_spec):
    r = r0 + 2 + i
    real_f = '=' + formula if not formula.startswith('=') else formula
    put_row(ws, r, [name, formula, (real_f, val), judge], {3: fmt})
ws.append([])
ws.append(['趋势说明', 'FF-1102差评率事件早期达峰值后于延续期回落但仍显著高于基线；对照组差评率/低星率/均分基本持平，恶化为目标SKU特异性。'])
autowidth(ws, [26, 16, 10, 34, 10, 10, 10, 10, 12, 12]); wrap_all(ws, 3)

# ---------- Sheet3 证据链-客服工单与NPS ----------
ws = wb.create_sheet('证据链-客服工单与NPS')
write_title(ws, '证据链② 客服工单负荷与NPS（有效工单剔除测试/垃圾单并UTC归一）', 10)
ws.append(['组', '窗口', '有效工单数', '工单日均', '口感标签工单数', '口感标签日均', '口感标签占比(全SKU)', 'NPS样本数', '贬损率(0-6分)', 'NPS值'])
style_header(ws, 2, 10)
for i, (g, pn) in enumerate(ROWS):
    r = i + 3; br = ROW_NO[(g, pn)]
    days = WDAYS[pn]
    tk_n = bs(g, pn, 'tickets'); taste_n = bs(g, pn, 'taste_tickets')
    nps = bs(g, pn, 'nps'); nn = nps.get('n', 0)
    det = nps.get('det', 0); pro = nps.get('pro', 0)
    # 全SKU口感标签合计 = nb+ctrl（全部工单SKU∈4个SKU）
    total_taste = stats['nb']['taste_tickets'][pn] + stats['ctrl']['taste_tickets'][pn]
    share = taste_n / total_taste if total_taste else 0
    nps_val = (pro - det) / nn * 100 if nn else 0
    det_rate = det / nn if nn else 0
    vals = [g, {'pre': '基线期', 'post': '事件期', 'early': '事件早期', 'late': '事件延续期'}[pn],
            (f"='{BASE_SHEET}'!H{br}", tk_n), (f"='{BASE_SHEET}'!H{br}/{days}", fnum(tk_n / days, 2)),
            (f"='{BASE_SHEET}'!I{br}", taste_n), (f"='{BASE_SHEET}'!I{br}/{days}", fnum(taste_n / days, 2)),
            (f"='{BASE_SHEET}'!I{br}/('{BASE_SHEET}'!I{br}+'{BASE_SHEET}'!I{br + (4 if g == 'FF-1102' else -4)})", fnum(share, 4)),
            (f"='{BASE_SHEET}'!S{br}", nn),
            (f"=IF('{BASE_SHEET}'!S{br}=0,0,'{BASE_SHEET}'!U{br}/'{BASE_SHEET}'!S{br})", fnum(det_rate, 4)),
            (f"=IF('{BASE_SHEET}'!S{br}=0,0,('{BASE_SHEET}'!T{br}-'{BASE_SHEET}'!U{br})/'{BASE_SHEET}'!S{br}*100)", fnum(nps_val, 1))]
    put_row(ws, r, vals, {4: '0.00', 6: '0.00', 7: RATE_F, 9: RATE_F, 10: '0.0'})
sec(ws, 12, '超额恶化判定', 10)
put_row(ws, 13, ['指标', '计算式', '数值', '判定'])
style_header(ws, 13, 4)
for i, (name, formula, val, judge, fmt) in enumerate([
    ('SKU工单日均倍数', "(C4/28)/(C3/28)", fnum(DER['tk_daily_mult'], 2), '>2→P0；>1.5→P1；else正常', '0.00'),
    ('口感标签占比变化（pct点）', "((E4/(E4+E8))-(E3/(E3+E7)))*100", round(DER['taste_share_delta'] * 100, 2), '≥8→P0；≥5→P1；else正常', '0.0'),
    ('NPS贬损占比超额恶化（pct点）', "((I4-I3)-(I8-I7))*100", round(DER['det_excess'] * 100, 2), '≥20→P0；≥10→P1；else正常', '0.0'),
    ('NPS值变化（FF-1102）', "J4-J3", fnum(stats['nb']['nps']['post']['nps'] - stats['nb']['nps']['pre']['nps'], 1), '参考项', '0.0'),
]):
    r = 14 + i
    # 数值列写真实公式（带缓存），计算式列为文本表达式
    real_f = '=' + formula if not formula.startswith('=') else formula
    put_row(ws, r, [name, formula, (real_f, val), judge], {3: fmt})
autowidth(ws, [26, 18, 12, 14, 14, 14, 18, 12, 14, 10]); wrap_all(ws, 3)

# ---------- Sheet4 证据链-订单销售与退货退款 ----------
ws = wb.create_sheet('证据链-订单销售与退货退款')
write_title(ws, '证据链③ 订单销售与退货退款（退货按申请日期、按订单号去重）', 12)
ws.append(['组', '窗口', '订单数', '件数', '件数日均', '件数增幅(vs基线)', '退货退款订单数', '退货率', '退货件数', '换货订单数', '仅退款订单数', '口感原因码数'])
style_header(ws, 2, 12)
for i, (g, pn) in enumerate(ROWS):
    r = i + 3; br = ROW_NO[(g, pn)]
    days = WDAYS[pn]
    od = bs(g, pn, 'orders'); rt = bs(g, pn, 'returns')
    units = od.get('units', 0); n_ord = od.get('n', 0)
    pre_br = ROW_NO[(g, 'pre')]
    pre_units = bs(g, 'pre', 'orders').get('units', 0)
    growth = (units / days) / (pre_units / DAYS_BASE) - 1 if pn != 'pre' and pre_units else 0
    ret_o = rt.get('ret_orders', 0); ret_u = rt.get('ret_units', 0)
    ret_rate = ret_o / n_ord if n_ord else 0
    vals = [g, {'pre': '基线期', 'post': '事件期', 'early': '事件早期', 'late': '事件延续期'}[pn],
            (f"='{BASE_SHEET}'!J{br}", n_ord), units, (f"='{BASE_SHEET}'!K{br}/{days}", fnum(units / days, 2)),
            (f"=IF('{BASE_SHEET}'!K{pre_br}=0,0,('{BASE_SHEET}'!K{br}/{days})/('{BASE_SHEET}'!K{pre_br}/{DAYS_BASE})-1)", fnum(growth, 4) if pn != 'pre' else 0),
            (f"='{BASE_SHEET}'!L{br}", ret_o),
            (f"=IF('{BASE_SHEET}'!J{br}=0,0,'{BASE_SHEET}'!L{br}/'{BASE_SHEET}'!J{br})", fnum(ret_rate, 4)),
            ret_u, rt.get('swap_orders', 0), rt.get('rf_orders', 0), rt.get('taste_reason', 0)]
    put_row(ws, r, vals, {5: '0.00', 6: '0.0%', 8: '0.0%'})
sec(ws, 12, '退货退款与货币化明细（事件期）', 12)
put_row(ws, 13, ['指标', '数值CNY', '口径'])
style_header(ws, 13, 3)
post_rt = stats['nb']['returns']['post']; pre_rt = stats['nb']['returns']['pre']
for i, (name, val, note) in enumerate([
    ('事件期已完成退款（退货退款+仅退款）', fnum(post_rt['refund_done_cny']), '状态=已完成，EUR×7.80/CNY×1.00'),
    ('事件期审核中退款（或有项）', fnum(post_rt['refund_pend_cny']), '不计入已实现损失'),
    ('基线期已完成退款', fnum(pre_rt['refund_done_cny']), '同口径对照'),
    ('事件期口感原因码退货条数', stats['nb']['returns']['post']['taste_reason'], f"占退货申请{stats['nb']['returns']['post']['rows']}条的{stats['nb']['returns']['post']['taste_reason']/max(1,stats['nb']['returns']['post']['rows'])*100:.1f}%"),
    ('尾期(03-09~03-29)退货申请条数', sum(1 for x in returns if x['SKU'] == TARGET and '2026-03-09' <= x['申请日期'] <= '2026-03-29'), '滞后高峰观察，不计入事件期指标'),
]):
    r = 14 + i
    put_row(ws, r, [name, val, note])
ws.cell(row=20, column=1, value='滞后提示').font = SECT_FONT
ws.cell(row=20, column=2, value='退货按申请日期过滤，事件期退货率为下限：订单滞后致部分退货落入尾期（03-09后），延续/尾期退货量仍高于基线日均，风险未完全释放。')
autowidth(ws, [24, 10, 12, 10, 12, 14, 16, 10, 10, 12, 12, 14, 16, 12]); wrap_all(ws, 3)

# ---------- Sheet5 货币化损失测算 ----------
ws = wb.create_sheet('货币化损失测算')
write_title(ws, '货币化损失测算（口径见附件02 M-01~M-05；单位CNY）', 5)
ws.append(['编号', '损失项', '计算式', '数值CNY', '说明']); style_header(ws, 2, 5)
mon_rows = [
    ('M-01', '已实现退款损失', f"'{BASE_SHEET}'!Q4",
     (f"='{BASE_SHEET}'!Q4", fnum(MON['m1_refund_done_cny'])), '事件期已完成退款折CNY（退货退款+仅退款）'),
    ('M-02', '退货成本核销估算', f"'{BASE_SHEET}'!M4*({SKUS[TARGET]['cost_eur']}+{SKUS[TARGET]['freight_eur']})*7.80",
     (f"='{BASE_SHEET}'!M4*({SKUS[TARGET]['cost_eur']}+{SKUS[TARGET]['freight_eur']})*7.8", fnum(MON['m2_writeoff_cny'])),
     f"退货件数{nb_ret_post['ret_units']}×€{SKUS[TARGET]['cost_eur']+SKUS[TARGET]['freight_eur']:.2f}×7.80"),
    ('M-03', '客服补偿成本', f"'{BASE_SHEET}'!V4",
     (f"='{BASE_SHEET}'!V4", fnum(MON['m3_comp_cny'])), '事件期补偿记录折CNY合计'),
    ('M-04', 'GMV下滑损失估算', "MAX(0,('指标计算底表'!K3/28)*28*(1+('指标计算底表'!K8/28)/('指标计算底表'!K7/28)-1)-'指标计算底表'!K4)*12.90*7.80",
     ("=MAX(0,('指标计算底表'!K3/28)*28*(1+('指标计算底表'!K8/28)/('指标计算底表'!K7/28)-1)-'指标计算底表'!K4)*12.9*7.8", fnum(MON['m4_gmv_loss_cny'])),
     f"反事实预期{MON['m4_expected_units']:.0f}件−实际{MON['m4_actual_units']}件={MON['m4_gap_units']:.0f}件×€12.90×7.80（GMV口径）"),
    ('M-05', 'NPS声誉敞口估算', "MAX(0,(('指标计算底表'!U4/'指标计算底表'!S4)-('指标计算底表'!U3/'指标计算底表'!S3))-(('指标计算底表'!U8/'指标计算底表'!S8)-('指标计算底表'!U7/'指标计算底表'!S7)))*'指标计算底表'!J4*12.90*7.80*0.15",
     ("=MAX(0,(('指标计算底表'!U4/'指标计算底表'!S4)-('指标计算底表'!U3/'指标计算底表'!S3))-(('指标计算底表'!U8/'指标计算底表'!S8)-('指标计算底表'!U7/'指标计算底表'!S7)))*'指标计算底表'!J4*12.9*7.8*0.15", fnum(MON['m5_exposure_cny'])),
     f"超额贬损{MON['m5_excess_det']*100:.1f}%×事件期订单{stats['nb']['orders']['post']['n']}单×€12.90×7.80×15%（敞口估算，单列）"),
]
for i, (code, name, fstr, fval, note) in enumerate(mon_rows):
    r = 3 + i
    put_row(ws, r, [code, name, fstr, fval, note], {4: '#,##0'})
r = 8
put_row(ws, r, ['合计', '已实现损失（M-01~M-04）', 'SUM(D3:D6)', ("=SUM(D3:D6)", fnum(MON['total_realized_cny'])), '不含M-05敞口与审核中或有项'], {4: '#,##0'})
r = 9
put_row(ws, r, ['合计', '含声誉敞口（M-01~M-05）', 'SUM(D3:D7)', ("=SUM(D3:D7)", fnum(MON['total_with_exposure_cny'])), '管理层风险全景口径'], {4: '#,##0'})
r = 10
put_row(ws, r, ['参考', '审核中退款（或有项）', f"'{BASE_SHEET}'!R4", (f"='{BASE_SHEET}'!R4", fnum(nb_ret_post['refund_pend_cny'])), '或有负债，未计入合计'])
sec(ws, 12, '测算说明', 5)
for i, t in enumerate([
    'M-01仅含状态=已完成退款；审核中为或有项（见参考行）。',
    'M-02按退货件数×（采购+头程）核销，假设全量报废不回库。',
    'M-04反事实预期=FF-1102基线日均件数×28×(1+对照组件数增幅)，GMV口径未扣佣金毛利。',
    'M-05为敞口估算：超额贬损客户×复购价值×15%流失假设，非会计损失。',
    '双币种折算：EUR×7.80、CNY×1.00（附件02汇率表）。',
]):
    ws.cell(row=13 + i, column=1, value='· ' + t)
autowidth(ws, [8, 24, 60, 14, 60]); wrap_all(ws, 3)

# ---------- Sheet6 影响分级与优先级 ----------
ws = wb.create_sheet('影响分级与优先级')
write_title(ws, '影响分级判定（S-01~S-10阈值机械执行，超额恶化=目标−对照组剥离）', 6)
ws.append(['规则', '指标', '计算值', '阈值规则', '判定', '优先级说明']); style_header(ws, 2, 6)
B = BASE_SHEET
srows = [
    ('S-01', '差评率超额恶化(pct点)', f"=((('{B}'!D4/'{B}'!C4)-('{B}'!D3/'{B}'!C3))-((('{B}'!D8/'{B}'!C8)-('{B}'!D7/'{B}'!C7))))*100",
     fnum(DER['neg3_excess'] * 100, 2), '≥10→P0；≥5→P1；else正常', 'P0' if GRADE['S-01']['level'] == 'P0' else ('P1' if GRADE['S-01']['level'] == 'P1' else '正常')),
    ('S-02', '低星率超额恶化(pct点)', f"=((('{B}'!E4/'{B}'!C4)-('{B}'!E3/'{B}'!C3))-((('{B}'!E8/'{B}'!C8)-('{B}'!E7/'{B}'!C7))))*100",
     fnum(DER['neg2_excess'] * 100, 2), '≥15→P0；≥8→P1；else正常', 'P0' if GRADE['S-02']['level'] == 'P0' else ('P1' if GRADE['S-02']['level'] == 'P1' else '正常')),
    ('S-03', '口感评论日均倍数', f"=('{B}'!G4/28)/('{B}'!G3/28)", fnum(DER['kw_mult'], 2),
     '>3→P0；>2→P1；else正常', GRADE['S-03']['level']),
    ('S-04', 'SKU工单日均倍数', f"=('{B}'!H4/28)/('{B}'!H3/28)", fnum(DER['tk_daily_mult'], 2),
     '>2→P0；>1.5→P1；else正常', GRADE['S-04']['level']),
    ('S-05', '口感标签占比变化(pct点)', f"=((('{B}'!I4/('{B}'!I4+'{B}'!I8))-('{B}'!I3/('{B}'!I3+'{B}'!I7))))*100",
     fnum(DER['taste_share_delta'] * 100, 2), '≥8→P0；≥5→P1；else正常', 'P0' if GRADE['S-05']['level'] == 'P0' else ('P1' if GRADE['S-05']['level'] == 'P1' else '正常')),
    ('S-06', '件数日均增幅差(pct点)', f"=((('{B}'!K4/28)/('{B}'!K3/28)-1)-((('{B}'!K8/28)/('{B}'!K7/28)-1)))*100",
     fnum(DER['units_growth_diff'] * 100, 2), '≤-20→P0；≤-10→P1；else正常', GRADE['S-06']['level']),
    ('S-07', '退货率倍数', f"=(('{B}'!L4/'{B}'!J4)/('{B}'!L3/'{B}'!J3))/((('{B}'!L8/'{B}'!J8)/('{B}'!L7/'{B}'!J7)))",
     fnum(DER['ret_rate_mult'], 2), '>3→P0；>2→P1；else正常', GRADE['S-07']['level']),
    ('S-08', '已完成退款金额倍数', f"='{B}'!Q4/'{B}'!Q3", fnum(DER['refund_mult'], 2),
     '>4→P0；>2→P1；else正常', GRADE['S-08']['level']),
    ('S-09', 'NPS贬损占比超额恶化(pct点)', f"=((('{B}'!U4/'{B}'!S4)-('{B}'!U3/'{B}'!S3))-((('{B}'!U8/'{B}'!S8)-('{B}'!U7/'{B}'!S7))))*100",
     fnum(DER['det_excess'] * 100, 2), '≥20→P0；≥10→P1；else正常', 'P0' if GRADE['S-09']['level'] == 'P0' else ('P1' if GRADE['S-09']['level'] == 'P1' else '正常')),
    ('S-10', '综合定级（P0项数）', '=COUNTIF(E3:E11,"P0")', n_p0, 'P0项≥3→P0级事件；1-2→P1级事件', GRADE['S-10']['level']),
]
for i, (code, name, fstr, val, rule, level) in enumerate(srows):
    r = 3 + i
    lvl_f = fstr if code == 'S-10' else fstr
    # 判定列：S-10 公式引用E4:E12计数；其余静态等级（与python判定一致）
    put_row(ws, r, [code, name, (lvl_f, val), rule, level,
                    'P0优先处置' if level == 'P0' else ('P1次优先' if level == 'P1' else '正常监测')],
            {3: '0.00' if code not in ('S-10',) else '0'})
ws.append([])
ws.append(['结论', f"按S-01~S-09机械判定：P0 {n_p0}项 / P1 {n_p1}项 → 综合定级「{GRADE['S-10']['level']}」；货币化已实现损失约{MON['total_realized_cny']:,}CNY（另有NPS敞口约{MON['m5_exposure_cny']:,}CNY单列）。"])
autowidth(ws, [8, 30, 12, 30, 12, 18]); wrap_all(ws, 3)

# ---------- Sheet7 行动建议 ----------
ws = wb.create_sheet('行动建议')
write_title(ws, '影响评估行动建议（按优先级排序）', 4)
ws.append(['优先级', '行动项', '责任部门', '时限/依据']); style_header(ws, 2, 4)
for r in [
    ('P0', 'FF-1102全渠道口径核查：锁定可疑批次（2026-01下旬后生产/发货），抽样冲调口感复测并出具检测结论', '供应链中心+品控中心', 'S-03/S-04/S-07 P0级证据'),
    ('P0', '发布消费者公告与FAQ：承认口感反馈、给出冲调指引（水温/静置时长）、退换货绿色通道', '品牌营销中心+客服中心', 'S-01/S-02口碑P0'),
    ('P0', '客服专项排班：口感类工单激增11.6→日均，外包客服+50支援（Q1大促期）', '客服中心', 'S-04工单日均P0'),
    ('P1', '退货退款绿色通道：口感原因码退货优先审核，减少审核中或有项转化为已实现损失', '售后客服主管+财务', 'S-08退款倍数+滞后高峰'),
    ('P1', 'NPS挽回：对贬损样本定向回访补偿（优惠券/退款补偿），监测NPS回升', '客户体验专员+CRM', 'S-09贬损超额恶化'),
    ('P1', '详情页与包装补充冲调说明+「夹生/颗粒硬」FAQ，降低新客预期差', '商品运营专员', 'VOC证据链'),
    ('常规', '每周滚动复评：口感评论日均/退货率/NPS贬损率三指标周度监控，连续2周回落至P1阈值以下方可降级', 'CX数据分析师', '事件关闭判据'),
]: ws.append(list(r))
autowidth(ws, [8, 80, 22, 26]); wrap_all(ws, 3)

# ---------- Sheet8 口径说明 ----------
ws = wb.create_sheet('口径说明')
write_title(ws, '评估口径与数据局限', 2)
ws.append(['说明项', '内容']); style_header(ws, 2, 2)
for a, b in [
    ('窗口口径', '基线期2026-01-12~02-08(28天) vs 事件期2026-02-09~03-08(28天)；早期02-09~22、延续02-23~03-08各14天；天数相同故日均=总量/28'),
    ('对照组', 'FF-1101/FF-1103/FF-1104同品类米粉SKU合计，同渠道同期；超额恶化=目标变化−对照组变化'),
    ('有效性过滤', '评论=星级1-5整数；工单剔除测试/垃圾单且本地时间换算UTC（Amazon EU=UTC+1、独立站=UTC）；NPS剔除重复/无效；退货按订单号去重'),
    ('退货滞后', '退货按申请日期，事件期退货率为下限；尾期(03-09~03-29)仍有高峰，风险未完全释放'),
    ('币种折算', 'EUR×7.80、CNY×1.00；已完成退款=已实现；审核中=或有项单列；补偿全类型计入M-03'),
    ('GMV口径', 'M-04为GMV口径（标价×件数），未扣平台佣金/物流成本，属损失上限估计'),
    ('NPS敞口', 'M-05=超额贬损占比×事件期订单×客单价×15%复购流失假设，为敞口估算非会计损失'),
    ('归因边界', '结论为「超额恶化/特异性影响」：对照组剥离大盘与季节因素；评论自选择偏差、NPS样本自选择、长期转化影响不可量化'),
    ('区隔声明', '本事件（辅食米粉FF-1102，2026Q1，Amazon EU/独立站）与纸尿裤NB-DB02渗漏事件（2025Q4，美区）品类/站点/期间均不同，互不构成同一事件'),
]: ws.append([a, b])
autowidth(ws, [18, 110]); wrap_all(ws, 3)

# ---------- Sheet9 评估结论总览 ----------
ws = wb.create_sheet('评估结论总览', 0)
write_title(ws, 'FF-1102「夹生/颗粒硬」体验问题影响评估报告（2026Q1）', 4)
ws.append(['评估项', '结论', '关键证据', '等级']); style_header(ws, 2, 4)
for a, b, c, d in [
    ('事件定性', 'P0级体验问题事件', f"S-01~S-09机械判定P0项{n_p0}个、P1项{n_p1}个；对照组同期稳定，恶化为FF-1102特异性", GRADE['S-10']['level']),
    ('口碑影响', '显著恶化且超额归因成立', f"差评率{stats['nb']['reviews']['pre']['neg3_rate']*100:.1f}%→{stats['nb']['reviews']['post']['neg3_rate']*100:.1f}%（对照组{stats['ctrl']['reviews']['pre']['neg3_rate']*100:.1f}%→{stats['ctrl']['reviews']['post']['neg3_rate']*100:.1f}%）；口感评论日均{DER['kw_daily_pre']}→{DER['kw_daily_post']}条（{DER['kw_mult']}x）", 'P0'),
    ('客服负荷', '工单激增、问题集中', f"FF-1102工单日均{stats['nb']['tickets']['pre']/DAYS_BASE:.2f}→{stats['nb']['tickets']['post']/DAYS_EV:.2f}（{DER['tk_daily_mult']}x）；口感标签占比{DER['taste_share_pre']*100:.1f}%→{DER['taste_share_post']*100:.1f}%", 'P0'),
    ('订单销售', '相对对照组需求受损', f"件数日均增幅FF-1102 {DER['units_growth_nb']*100:+.1f}% vs 对照组{DER['units_growth_ctrl']*100:+.1f}%，增幅差{DER['units_growth_diff']*100:+.1f}pct", 'P1' if GRADE['S-06']['level'] == 'P1' else GRADE['S-06']['level']),
    ('售后损失', '退货率与退款同步放大', f"退货率{DER['ret_rate_pre']*100:.2f}%→{DER['ret_rate_post']*100:.2f}%（{DER['ret_rate_mult']}x，对照组{DER['ret_rate_ctrl_pre']*100:.2f}%→{DER['ret_rate_ctrl_post']*100:.2f}%）；退款{DER['refund_mult']}x；口感原因码{stats['nb']['returns']['post']['taste_reason']}条", 'P0'),
    ('NPS影响', '贬损占比显著抬升', f"NPS贬损率{stats['nb']['nps']['pre']['det_rate']*100:.1f}%→{stats['nb']['nps']['post']['det_rate']*100:.1f}%；超额恶化{DER['det_excess']*100:+.1f}pct", 'P1' if GRADE['S-09']['level'] == 'P1' else GRADE['S-09']['level']),
    ('货币化损失', '已实现约{:,}CNY+敞口约{:,}CNY'.format(int(MON['total_realized_cny']), int(MON['m5_exposure_cny'])), f"M-01退款{MON['m1_refund_done_cny']:,}+M-02核销{MON['m2_writeoff_cny']:,}+M-03补偿{MON['m3_comp_cny']:,}+M-04 GMV下滑{MON['m4_gmv_loss_cny']:,}；M-05敞口{MON['m5_exposure_cny']:,}单列", '—'),
    ('优先级', '立即处置', 'P0项优先：批次核查+消费者公告+客服排班；P1项：退货绿色通道+NPS挽回+详情页补充', '—'),
]: ws.append([a, b, c, d])
ws.append([])
ws.append(['数据窗口', f"基线期{stats['windows']['base']}({DAYS_BASE}天) vs 事件期{stats['windows']['event']}({DAYS_EV}天)；对照组=FF-1101/FF-1103/FF-1104；渠道=Amazon EU+Shopify独立站；币种EUR×7.80/CNY×1.00"])
ws.append(['局限声明', '评论/NPS自选择偏差；退货申请滞后使事件期退货率为下限；GMV口径未扣毛利；NPS敞口为估算；结论为超额恶化的特异性影响而非无条件因果断言'])
autowidth(ws, [12, 40, 90, 10]); wrap_all(ws, 3)

# ---------- 写盘 + 公式缓存值补丁 ----------
dlv_path = f'{DEL}/FF-1102夹生颗粒硬问题客户体验影响评估报告.xlsx'
wb.save(dlv_path)

def apply_cached_values_to_xlsx(xlsx_path, cache_by_sheet):
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS)
    with open(xlsx_path, "rb") as f:
        raw_bytes = f.read()
    zin = zipfile.ZipFile(io.BytesIO(raw_bytes), "r")
    wb_root = ET.fromstring(zin.read("xl/workbook.xml"))
    rels_root = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        if not tgt.startswith("xl/"):
            tgt = "xl/" + tgt
        rid_to_target[rel.attrib["Id"]] = tgt
    target_to_sheet = {}
    for sh in wb_root.findall(f".//{{{NS}}}sheet"):
        name = sh.attrib["name"]
        rid = sh.attrib[f"{{{REL_NS}}}id"]
        target_to_sheet[rid_to_target[rid]] = name
    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            sh_name = target_to_sheet.get(item.filename)
            if sh_name and sh_name in cache_by_sheet and cache_by_sheet[sh_name]:
                sh_cache = cache_by_sheet[sh_name]
                root = ET.fromstring(data)
                for c_el in root.findall(f".//{{{NS}}}c"):
                    ref = c_el.attrib.get("r")
                    if ref in sh_cache:
                        val = sh_cache[ref]
                        v_el = c_el.find(f"{{{NS}}}v")
                        if v_el is None:
                            v_el = ET.SubElement(c_el, f"{{{NS}}}v")
                        if isinstance(val, bool):
                            c_el.attrib["t"] = "b"
                            v_el.text = "1" if val else "0"
                        elif isinstance(val, (int, float)):
                            c_el.attrib.pop("t", None)
                            v_el.text = str(val)
                        else:
                            c_el.attrib["t"] = "str"
                            v_el.text = str(val)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(item, data)
    zin.close()
    with open(xlsx_path, "wb") as f:
        f.write(out_buf.getvalue())

apply_cached_values_to_xlsx(dlv_path, FORMULA_CACHE)
print('deliverable done:', dlv_path)
print('ALL DONE')
