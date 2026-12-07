#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037529601494847 评估新客长期价值（P2 meta_hit=false）
# 场景：棉朵BloomBaby 2024H2新客cohort（2024-07-01~2024-12-31首购）长期价值分层评估；
# 三维口径=渠道×人群×时间窗(T+30/90/180/365)，产出LTV/CAC排序、CAC回收期与2026预算建议。
# 全部派生数字由本脚本机械重算，不硬编码进 answer.json。
import json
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
COHORT_START = '2024-07-01'
COHORT_END = '2024-12-31'
EVAL_DATE = '2026-01-15'
REPORT_NO = 'LTV-2024H2-20260115'
MARGIN = 0.30  # 贡献毛利率：已扣商品成本、平台佣金、物流与支付费用

# 时间窗 -> 月度复购曲线累计月数（T+30≈M1、T+90≈M3、T+180≈M6、T+365≈M12）
WINDOWS = [(30, 1, 'T+30'), (90, 3, 'T+90'), (180, 6, 'T+180'), (365, 12, 'T+365')]


def r2(x):
    return round(x + 1e-9, 2)


def pct1(a, b):
    return round(a / b * 100 + 1e-9, 1)


def iround(x):
    return int(x + 0.5)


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
    fill_sheet(ws, title, ['项目', '内容'], rows, [18, 120])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


# ============ 渠道（6）============
# aov_factor：渠道首单客单价系数（相对人群基础客单价）
CHANNELS = [
    ('CH-DOUYIN', '抖音信息流投放', 0.85,
     '兴趣定向+直播间成交，泛人群触达为主，单首单贡献偏薄、依赖复购回收CAC'),
    ('CH-TMALL', '天猫关键词直通车', 1.00,
     '搜索高意图词投放，奶粉/纸尿裤品类词为主，首单质量高'),
    ('CH-XHS', '小红书种草+商城', 1.15,
     '母婴KOC种草内容导流商城，客单价高于站内均值'),
    ('CH-WX', '微信私域（公众号+社群+小程序）', 1.05,
     '老客转介绍与社群裂变获客，边际成本低、复购基础好'),
    ('CH-STORE', '线下门店自然到店+扫码', 0.95,
     '门店自然客扫码注册为主，投放仅扫码券/地推激活，CAC最低'),
    ('CH-CROSS', '跨境渠道（独立站+保税仓）', 1.60,
     '进口奶粉/辅食跨境独立站与代购渠道，客单价最高、履约周期长'),
]

# ============ 人群分群（4）============
# monthly_orders[m-1] = 该人群每新客在第m个自然月的期望复购单数（无条件期望，已含复购概率）
SEGMENTS = [
    ('G1', '孕早期准妈妈（孕0-12周）', 620, 520, 0.42,
     [0.01, 0.01, 0.02, 0.03, 0.05, 0.08, 0.10, 0.10, 0.09, 0.08, 0.07, 0.06],
     '年龄20-35岁；孕周0-12周；月消费力¥800-3,000；'
     '渠道来源偏好=抖音/小红书种草内容触达；'
     '行为特征=近90天搜索「待产包/孕产期营养」≥2次 或 加购未转化≥1次；'
     '首单品类=待产包/孕妇奶粉/纸尿裤预售；产后转化为0-6月家庭是其LTV主要来源'),
    ('G2', '孕中晚期准妈妈（孕13-40周）', 780, 640, 0.68,
     [0.12, 0.14, 0.14, 0.13, 0.12, 0.11, 0.10, 0.09, 0.08, 0.07, 0.06, 0.05],
     '年龄20-38岁；孕周13-40周；月消费力¥1,000-4,000；'
     '渠道来源偏好=天猫搜索词/小红书对比内容；'
     '行为特征=近90天搜索「纸尿裤/奶粉」≥3次 且 加购≥2次，或到店体验≥1次；'
     '首单品类=纸尿裤囤货/奶粉阶段装；分娩后复购强度逐步衰减'),
    ('G3', '0-6月新生儿家庭', 560, 480, 0.88,
     [0.30, 0.30, 0.30, 0.28, 0.26, 0.24, 0.22, 0.20, 0.18, 0.16, 0.14, 0.12],
     '主购人年龄25-40岁；宝宝月龄0-6月（按首购时点判定）；月消费力¥1,500-5,000；'
     '渠道来源偏好=天猫/私域复购/跨境奶粉；'
     '行为特征=奶粉/纸尿裤复购周期≤45天，首购后30天内加购频次高；'
     '首单品类=奶粉+纸尿裤月配；为全品牌复购最强人群，曲线随宝宝月龄自然衰减'),
    ('G4', '6-24月幼儿家庭', 460, 380, 0.71,
     [0.12, 0.12, 0.11, 0.11, 0.10, 0.10, 0.09, 0.08, 0.08, 0.07, 0.07, 0.06],
     '主购人年龄25-42岁；宝宝月龄6-24月（按首购时点判定）；月消费力¥800-3,500；'
     '渠道来源偏好=跨境/门店/小红书；'
     '行为特征=辅食/洗护/玩具类目月浏览≥4次 或 加购辅食≥2次；'
     '首单品类=辅食/洗护/益智玩具；客单价低于奶粉纸尿裤主力人群'),
]

# ============ 新客 cohort 单元格（渠道×人群=24格）============
# (channel_key, segment_key, 获客花费¥, 新客数)；花费为2024-07~12投放合计
CELLS = [
    # 抖音信息流
    ('CH-DOUYIN', 'G1', 780000, 2900),
    ('CH-DOUYIN', 'G2', 600000, 2920),
    ('CH-DOUYIN', 'G3', 510000, 2550),
    ('CH-DOUYIN', 'G4', 350000, 1890),
    # 天猫关键词直通车
    ('CH-TMALL', 'G1', 300000, 2600),
    ('CH-TMALL', 'G2', 380000, 3050),
    ('CH-TMALL', 'G3', 420000, 3300),
    ('CH-TMALL', 'G4', 260000, 2050),
    # 小红书
    ('CH-XHS', 'G1', 250000, 1150),
    ('CH-XHS', 'G2', 260000, 1300),
    ('CH-XHS', 'G3', 220000, 1100),
    ('CH-XHS', 'G4', 180000, 900),
    # 微信私域
    ('CH-WX', 'G1', 90000, 1300),
    ('CH-WX', 'G2', 120000, 1650),
    ('CH-WX', 'G3', 150000, 1950),
    ('CH-WX', 'G4', 100000, 1250),
    # 线下门店
    ('CH-STORE', 'G1', 30000, 480),
    ('CH-STORE', 'G2', 60000, 950),
    ('CH-STORE', 'G3', 80000, 1250),
    ('CH-STORE', 'G4', 50000, 780),
    # 跨境渠道
    ('CH-CROSS', 'G1', 40000, 190),
    ('CH-CROSS', 'G2', 260000, 1100),
    ('CH-CROSS', 'G3', 240000, 950),
    ('CH-CROSS', 'G4', 180000, 700),
]

CH_MAP = {k: (n, f, note) for k, n, f, note in CHANNELS}
SEG_MAP = {k: (n, aov, rep, rate, monthly, fields) for k, n, aov, rep, rate, monthly, fields in SEGMENTS}


def cum_orders(monthly, m):
    return sum(monthly[:m])


def build_cells():
    rows = []
    for ck, sk, spend, n in CELLS:
        cname, afactor, _ = CH_MAP[ck]
        sname, base_aov, rep_aov, rate365, monthly, fields = SEG_MAP[sk]
        first_aov = base_aov * afactor
        assert abs(first_aov - round(first_aov)) < 1e-9, f'{ck}x{sk} aov非整数 {first_aov}'
        first_aov = int(round(first_aov))
        cac = spend / n
        first_contrib = first_aov * MARGIN
        ltv = {}
        for days, m, tag in WINDOWS:
            rep_cum = cum_orders(monthly, m)
            ltv[tag] = MARGIN * (first_aov + rep_cum * rep_aov)
        rows.append(OrderedDict([
            ('channel_key', ck), ('channel', cname), ('seg_key', sk), ('segment', sname),
            ('spend', spend), ('new_customers', n), ('cac', r2(cac)),
            ('first_aov', first_aov), ('first_gmv', n * first_aov),
            ('first_contrib', r2(first_contrib)),
            ('ltv30', r2(ltv['T+30'])), ('ltv90', r2(ltv['T+90'])),
            ('ltv180', r2(ltv['T+180'])), ('ltv365', r2(ltv['T+365'])),
            ('ratio180', r2(ltv['T+180'] / cac)), ('ratio365', r2(ltv['T+365'] / cac)),
            ('ltv180_raw', ltv['T+180']), ('ltv365_raw', ltv['T+365']),
            ('rep_orders_365', cum_orders(monthly, 12)),
        ]))
    return rows


def payback_days(cell):
    """CAC回收期：首单贡献为D0锚点，窗口LTV为D30/90/180/365锚点，分段线性插值。
    首单贡献已覆盖CAC→0天；T+365仍未覆盖→None（未回收）。"""
    anchors = [(0, cell['first_contrib']), (30, cell['ltv30']), (90, cell['ltv90']),
               (180, cell['ltv180']), (365, cell['ltv365'])]
    cac = cell['spend'] / cell['new_customers']
    if cac <= anchors[0][1]:
        return 0.0
    for (d0, v0), (d1, v1) in zip(anchors, anchors[1:]):
        if v1 >= cac:
            if v1 == v0:
                return float(d1)
            return d0 + (cac - v0) / (v1 - v0) * (d1 - d0)
    return None


def tier_of(ratio180, pb):
    if pb is None or ratio180 < 1.2:
        return 'C'
    if ratio180 >= 3.0:
        return 'S'
    if ratio180 >= 2.0:
        return 'A'
    return 'B'


BUDGET_ADJ = {'S': 0.25, 'A': 0.0, 'B': -0.15, 'C': -0.40}

CELLS = build_cells()
for c in CELLS:
    pb = payback_days(c)
    c['payback'] = None if pb is None else round(pb, 1)
    c['tier'] = tier_of(c['ratio180'], c['payback'])
    c['budget_adj'] = BUDGET_ADJ[c['tier']]
    c['spend_2026'] = r2(c['spend'] * (1 + c['budget_adj']))

assert len(CELLS) == 24
assert {(c['channel_key'], c['seg_key']) for c in CELLS} == {
    (ck, sk) for ck, _, _, _ in CHANNELS for sk, *_ in SEGMENTS}

TOTAL_SPEND = sum(c['spend'] for c in CELLS)
TOTAL_CUSTOMERS = sum(c['new_customers'] for c in CELLS)
BLENDED_CAC = TOTAL_SPEND / TOTAL_CUSTOMERS
TOTAL_FIRST_GMV = sum(c['first_gmv'] for c in CELLS)
TOTAL_SPEND_2026 = sum(c['spend_2026'] for c in CELLS)


def aggregate_group(rows):
    """按格集合聚合：贡献总额口径的LTV/CAC + 加权LTV曲线回收期。"""
    spend = sum(c['spend'] for c in rows)
    n = sum(c['new_customers'] for c in rows)
    out = OrderedDict([('spend', spend), ('new_customers', n), ('blended_cac', r2(spend / n))])
    for tag, col in [('T+30', 'ltv30'), ('T+90', 'ltv90'), ('T+180', 'ltv180'), ('T+365', 'ltv365')]:
        contrib = sum(c['new_customers'] * c[col] for c in rows)
        out[f'ltv_cac_{tag}'] = r2(contrib / spend)
        out[f'contrib_{tag}'] = r2(contrib)
    wavg = {col: sum(c['new_customers'] * c[col] for c in rows) / n
            for col in ['first_contrib', 'ltv30', 'ltv90', 'ltv180', 'ltv365']}
    anchors = [(0, wavg['first_contrib']), (30, wavg['ltv30']), (90, wavg['ltv90']),
               (180, wavg['ltv180']), (365, wavg['ltv365'])]
    cac = spend / n
    pb = 0.0 if cac <= anchors[0][1] else None
    if pb is None:
        for (d0, v0), (d1, v1) in zip(anchors, anchors[1:]):
            if v1 >= cac:
                pb = round(d0 + (cac - v0) / (v1 - v0) * (d1 - d0), 1)
                break
    out['payback_days'] = pb
    out['tier_mix'] = {t: sum(1 for c in rows if c['tier'] == t) for t in 'SABC'}
    out['spend_2026'] = r2(sum(c['spend_2026'] for c in rows))
    return out


BY_CHANNEL = OrderedDict()
for k, name, af, note in CHANNELS:
    rows = [c for c in CELLS if c['channel_key'] == k]
    d = aggregate_group(rows)
    d = OrderedDict([('name', name), ('aov_factor', af), ('note', note)] + list(d.items()))
    d['budget_delta'] = r2(d['spend_2026'] - d['spend'])
    d['budget_delta_pct'] = pct1(d['spend_2026'], d['spend']) - 100
    BY_CHANNEL[k] = d

BY_SEGMENT = OrderedDict()
for k, name, base, rep, rate, monthly, fields in SEGMENTS:
    rows = [c for c in CELLS if c['seg_key'] == k]
    d = aggregate_group(rows)
    d = OrderedDict([('name', name), ('base_aov', base), ('rep_aov', rep),
                     ('repurchase_rate_365', rate)] + list(d.items()))
    BY_SEGMENT[k] = d

TIER_ORDER = {'S': 0, 'A': 1, 'B': 2, 'C': 3}
RANK_180 = sorted(CELLS, key=lambda c: (-c['ratio180'], c['channel'], c['seg_key']))
RANK_365 = sorted(CELLS, key=lambda c: (-c['ratio365'], c['channel'], c['seg_key']))
CH_RANK = sorted(BY_CHANNEL.items(), key=lambda kv: (-kv[1]['ltv_cac_T+365'], kv[0]))
TIER_COUNT = {t: sum(1 for c in CELLS if c['tier'] == t) for t in 'SABC'}
PAYBACK_NONE = [c for c in CELLS if c['payback'] is None]
PAYBACK_GT180 = [c for c in CELLS if c['payback'] is not None and c['payback'] > 180]
TOP5_365 = RANK_365[:5]
BOTTOM5_365 = RANK_365[-5:]

# ============ 机械勾稽断言 ============
assert TOTAL_SPEND == 5910000 and TOTAL_CUSTOMERS == 38260
assert len(PAYBACK_NONE) == 1 and PAYBACK_NONE[0]['channel_key'] == 'CH-DOUYIN' and PAYBACK_NONE[0]['seg_key'] == 'G1'
assert TIER_COUNT == {'S': 9, 'A': 5, 'B': 5, 'C': 5}
for sk, *_rest in SEGMENTS:
    monthly = SEG_MAP[sk][4]
    # G3/G4随宝宝月龄单调衰减；G1/G2含分娩迁移，允许先抑后扬/局部起伏
    if sk in ('G3', 'G4'):
        assert all(monthly[i] >= monthly[i + 1] for i in range(11)), f'{sk}曲线非单调衰减'
    cum12 = cum_orders(monthly, 12)
    rate = SEG_MAP[sk][3]
    assert cum12 / rate >= 1.0, f'{sk} 人均复购单数<1'
# 窗口累计单调
for c in CELLS:
    assert c['ltv30'] <= c['ltv90'] <= c['ltv180'] <= c['ltv365']
    assert c['first_contrib'] <= c['ltv30']
# 聚合勾稽：渠道花费/新客合计=总账
assert sum(d['spend'] for d in BY_CHANNEL.values()) == TOTAL_SPEND
assert sum(d['new_customers'] for d in BY_CHANNEL.values()) == TOTAL_CUSTOMERS
assert sum(d['spend'] for d in BY_SEGMENT.values()) == TOTAL_SPEND
assert sum(d['new_customers'] for d in BY_SEGMENT.values()) == TOTAL_CUSTOMERS
assert abs(sum(d['spend_2026'] for d in BY_CHANNEL.values()) - TOTAL_SPEND_2026) < 0.01

# ============ 附件01 新客人群定义与分群规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '人群分群定义'
fill_sheet(ws, f'{BRAND} · 附件01 2024H2新客人群分群定义（评估基准日{EVAL_DATE}）',
           ['人群编码', '人群名称', '可执行字段（年龄段/孕期或月龄/消费力/渠道来源/行为特征）',
            '基础客单价¥', '复购客单价¥', 'T+365复购率', 'cohort新客数', 'cohort获客花费', '备注'],
           [(k, name, fields, base, rep, f'{rate:.2f}', f'{BY_SEGMENT[k]["new_customers"]:,}人',
             f'¥{BY_SEGMENT[k]["spend"]:,.0f}',
             {'G1': 'LTV后置，产后转化是主要增量', 'G2': '分娩后复购衰减',
              'G3': '复购最强主力人群', 'G4': '辅食洗护低频复购'}[k])
            for k, name, base, rep, rate, monthly, fields in SEGMENTS],
           [10, 20, 95, 12, 12, 12, 12, 14, 26])
ws = wb.create_sheet('分群判定规则')
fill_sheet(ws, '分群判定顺序与边界规则',
           ['规则', '内容'],
           [('判定顺序', '先按宝宝月龄/孕周判定人群：孕周0-12周→G1；孕周13-40周→G2；宝宝月龄0-6月→G3；宝宝月龄6-24月→G4。孕周与月龄互斥，不会同时命中两群。'),
            ('边界1', '孕周满13周（孕3月+1天）即由G1转入G2；宝宝满7月龄即由G3转入G4。'),
            ('边界2', '孕期人群以预产期倒推孕周；宝宝月龄以出生日期计算，均以首购时点为准。'),
            ('排除1', '首购前已是会员/有历史订单者不计入新客cohort（存量唤醒不属拉新评估范围）。'),
            ('排除2', '跨境渠道退货未完成履约的订单不计入新客数，仅计完成签收首单。'),
            ('去重', '同一消费者多渠道接触按末次有效点击归因至单一获客渠道；同一人群多标签时按判定顺序取第一命中。'),
            ('cohort口径', '新客=2024-07-01~2024-12-31完成首单签收的独立消费者；本cohort共38,260人。')],
           [14, 120])
ws = wb.create_sheet('字段完备性自检')
fill_sheet(ws, '可执行字段完备性核对（评估要求五类字段齐备）',
           ['人群', '年龄段', '孕期/月龄阶段', '消费力档', '渠道来源', '行为特征', '结论'],
           [(name, '有' if any(x in fields for x in ['年龄']) else '缺',
             '有', '有', '有', '有', '齐备')
            for k, name, base, rep, rate, monthly, fields in SEGMENTS],
           [16, 10, 14, 10, 10, 12, 10])
save(wb, ATT, '附件01_新客人群定义与分群规则.xlsx')

# ============ 附件02 渠道投放与新客归因台账 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '渠道投放总账'
rows = []
for k, name, af, note in CHANNELS:
    d = BY_CHANNEL[k]
    rows.append((k, name, d['spend'], d['new_customers'], d['blended_cac'],
                 f'{pct1(d["new_customers"], TOTAL_CUSTOMERS)}%',
                 f'{pct1(d["spend"], TOTAL_SPEND)}%', note))
rows.append(('合计', '全渠道', TOTAL_SPEND, TOTAL_CUSTOMERS, r2(BLENDED_CAC), '100.0%', '100.0%',
             f'混合CAC=¥{BLENDED_CAC:,.2f}'))
fill_sheet(ws, f'{BRAND} · 附件02 渠道投放与新客归因台账（cohort {COHORT_START}~{COHORT_END}）',
           ['渠道编码', '渠道名称', '获客花费¥', '新客数', '混合CAC¥', '新客占比', '花费占比', '渠道策略说明'],
           rows, [12, 26, 13, 10, 11, 10, 10, 70])
ws = wb.create_sheet('归因口径规则')
fill_sheet(ws, '获客归因与去重口径',
           ['规则项', '口径'],
           [('归因模型', '末次有效点击归因：消费者完成首单签收前最后一次有效渠道触点计为获客渠道；无点击记录的自然流量按渠道自有口径归属。'),
            ('去重', '同一消费者多渠道触达只计一次新客，归因至末次有效点击渠道；跨渠道重复投放不重复计数。'),
            ('私域归因', '微信公众号关注/社群入群/小程序首次授权注册，且首单经私域链接或店员码完成，计入微信私域。'),
            ('门店归因', '门店自然到店扫码注册或店员引导首单，计入线下门店；纯自然流量未扫码不计入获客cohort。'),
            ('跨境归因', '跨境独立站注册并完成保税仓首单签收计入跨境渠道；代购线下渠道不计入。'),
            ('时间窗', '获客花费与新客数均为2024-07-01~2024-12-31首购签收口径；2025年及以后复购不计入本cohort获客成本。'),
            ('数据来源', '投放平台报表（巨量/直通车/聚光/腾讯广告）+订单中台首单归因标签+门店POS扫码台账+跨境独立站注册日志。')],
           [14, 120])
ws = wb.create_sheet('渠道-人群投放结构')
rows = []
for k, name, af, note in CHANNELS:
    cells = [c for c in CELLS if c['channel_key'] == k]
    for c in cells:
        rows.append((name, c['segment'].split('（')[0], c['spend'], c['new_customers'], c['cac'],
                     f"{pct1(c['new_customers'], BY_CHANNEL[k]['new_customers'])}%"))
fill_sheet(ws, '渠道内人群投放结构（24格底账，供三维矩阵核对）',
           ['渠道', '人群', '花费¥', '新客数', '单格CAC¥', '占本渠道新客比'], rows,
           [24, 16, 12, 10, 11, 14])
ws2 = wb.create_sheet('渠道投放合计校验')
fill_sheet(ws2, '渠道投放合计校验（与总账勾稽）', ['渠道', '花费合计¥', '新客合计', '混合CAC¥'],
           [(name, d['spend'], d['new_customers'], d['blended_cac']) for k, name, af, note in CHANNELS for d in [BY_CHANNEL[k]]],
           [26, 13, 11, 11])
save(wb, ATT, '附件02_渠道投放与新客归因台账.xlsx')

# ============ 附件03 新客首购与复购交易汇总 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '首购交易明细'
rows = []
for c in CELLS:
    rows.append((c['channel'], c['segment'].split('（')[0], c['new_customers'],
                 c['new_customers'], c['first_gmv'], c['first_aov'],
                 c['first_contrib'], c['cac']))
fill_sheet(ws, f'{BRAND} · 附件03 cohort首购交易汇总（{COHORT_START}~{COHORT_END}首购签收）',
           ['渠道', '人群', '新客数', '首单订单数', '首单GMV¥', '首单AOV¥',
            '首单贡献毛利¥(30%)', '获客CAC¥'], rows,
           [24, 16, 10, 11, 13, 11, 17, 11])
ws = wb.create_sheet('人群复购汇总')
rows = []
for k, name, base, rep, rate, monthly, fields in SEGMENTS:
    n_seg = BY_SEGMENT[k]['new_customers']
    for days, m, tag in WINDOWS:
        rep_orders = n_seg * cum_orders(monthly, m)
        rep_gmv = rep_orders * rep
        rows.append((k, name, tag, m, f'{cum_orders(monthly, m):.2f}',
                     f'{rep_orders:,.0f}', f'{rep_gmv:,.0f}', f'{rep_gmv * MARGIN:,.0f}'))
    rep_orders_365 = n_seg * cum_orders(monthly, 12)
    repurchasers = n_seg * rate
    rows.append((k, name, 'T+365复购率/人均单数', 12, f'{rate:.2f}',
                 f'{repurchasers:,.0f}人', f'{rep_orders_365 / repurchasers:.2f}单/复购人', ''))
fill_sheet(ws, '人群级复购汇总（复购行为按人群建模，渠道内同人群假设一致）',
           ['人群', '人群名称', '窗口', '累计月数', '人均期望复购单数', '累计复购单数', '累计复购GMV¥', '累计复购贡献¥'],
           rows, [8, 18, 20, 9, 16, 14, 14, 15])
ws = wb.create_sheet('三维LTV底账')
rows = []
for c in CELLS:
    rows.append((c['channel'], c['segment'].split('（')[0], c['new_customers'], c['cac'],
                 c['first_aov'], c['ltv30'], c['ltv90'], c['ltv180'], c['ltv365'],
                 c['ratio180'], c['ratio365'],
                 '未回收(>365天)' if c['payback'] is None else f'{c["payback"]:.1f}天', c['tier']))
fill_sheet(ws, '渠道×人群×时间窗 LTV底账（每新客贡献毛利¥；LTV/CAC=窗口LTV÷CAC）',
           ['渠道', '人群', '新客数', 'CAC¥', '首单AOV¥', 'LTV@T+30', 'LTV@T+90',
            'LTV@T+180', 'LTV@T+365', 'LTV/CAC@180', 'LTV/CAC@365', 'CAC回收期', '分层'],
           rows, [24, 16, 10, 10, 11, 10, 10, 10, 10, 12, 12, 14, 8])
save(wb, ATT, '附件03_新客首购与复购交易汇总.xlsx')

# ============ 附件04 LTV测算规则与参数 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'LTV测算口径'
kv_sheet(ws, f'{BRAND} · 附件04 LTV测算规则与参数（评估基准日{EVAL_DATE}）', [
    ('评估对象', f'cohort={COHORT_START}~{COHORT_END}完成首单签收新客，共{TOTAL_CUSTOMERS:,}人、获客花费¥{TOTAL_SPEND:,.0f}。'),
    ('LTV定义', '单个新客在首购后第w天前产生的累计贡献毛利（元/人）。LTV(w)=贡献毛利率×(首单AOV+窗口内期望复购单数×复购客单价)。'),
    ('贡献毛利率', f'{MARGIN:.0%}：已扣商品成本、平台佣金、物流与支付费用；不含固定运营费分摊。'),
    ('时间窗映射', 'T+30→第1个月、T+90→第3个月、T+180→第6个月、T+365→第12个月；复购曲线按自然月累计。'),
    ('cohort成熟度', '最晚首购日2024-12-31距评估基准日2026-01-15为380天≥365天，全部窗口100%成熟，无需成熟度折算；未成熟窗口不纳入本评估。'),
    ('CAC口径', '单格CAC=该渠道×人群获客花费÷新客数；渠道混合CAC=渠道花费÷渠道新客数；全盘混合CAC=¥%.2f。' % BLENDED_CAC),
    ('LTV/CAC口径', 'LTV/CAC(w)=窗口w的每新客LTV÷该格CAC；渠道级LTV/CAC=Σ(新客数×格LTV)÷Σ花费（贡献总额口径）。'),
    ('CAC回收期', '首单贡献为D0锚点，T+30/90/180/365 LTV为后续锚点，分段线性插值求累计贡献首次≥CAC的天数；首单贡献已覆盖CAC记0天；T+365仍未覆盖记「未回收(>365天)」。'),
    ('复购曲线来源', '人群月度复购强度曲线由2024H2 cohort复购订单实测拟合（人均期望复购单数，无条件口径，已含复购概率与流失）；G1/G2随分娩后月龄迁移呈先抑后扬/衰减形态，G3随宝宝月龄自然衰减。'),
    ('人群内同质假设', '同一人群在不同渠道的复购强度假设一致（复购由人群消费周期驱动而非渠道驱动）；渠道差异体现在首单AOV系数与CAC。'),
])
ws = wb.create_sheet('人群客单与复购参数')
ws.title = '人群月度复购曲线'
rows = []
for m in range(1, 13):
    tag = {1: 'T+30', 3: 'T+90', 6: 'T+180', 12: 'T+365'}.get(m, '')
    rows.append([f'第{m}月' + (f'（{tag}）' if tag else '')] +
                [f'{SEG_MAP[k][4][m - 1]:.2f}' for k, *_ in SEGMENTS])
fill_sheet(ws, '人群月度复购强度曲线（人均期望复购单数/月；括号内为对应评估窗口）',
           ['月份'] + [f'{k}' for k, *_ in SEGMENTS],
           rows, [18, 12, 12, 12, 12])
ws2 = wb.create_sheet('窗口累计与复购率')
rows = []
for days, m, tag in WINDOWS:
    rows.append([tag, f'{days}天≈第{m}月',
                 '、'.join(f'{k}={cum_orders(SEG_MAP[k][4], m):.2f}' for k, *_ in SEGMENTS)])
for k, name, base, rep, rate, monthly, fields in SEGMENTS:
    rows.append([f'{k} T+365复购率', f'{rate:.2f}',
                 f'复购人={BY_SEGMENT[k]["new_customers"] * rate:,.0f}，人均复购单数={cum_orders(monthly, 12) / rate:.2f}'])
fill_sheet(ws2, '时间窗累计复购单数与T+365复购率',
           ['项目', '数值', '说明'], rows, [20, 30, 90])
ws3 = wb.create_sheet('渠道客单系数')
fill_sheet(ws3, '渠道首单客单价系数（首单AOV=人群基础客单价×渠道系数）',
           ['渠道', '系数', '系数依据'],
           [(name, af, note) for k, name, af, note in CHANNELS], [26, 8, 100])
ws4 = wb.create_sheet('参数汇总')
fill_sheet(ws4, '核心参数一览',
           ['参数', '取值', '说明'],
           [('贡献毛利率', f'{MARGIN:.0%}', '扣商品成本/平台佣金/物流/支付费后'),
            ('评估cohort', f'{COHORT_START}~{COHORT_END}', '首购签收新客'),
            ('评估基准日', EVAL_DATE, '全部窗口100%成熟'),
            ('时间窗', 'T+30/T+90/T+180/T+365', '映射第1/3/6/12个月'),
            ('分层阈值', 'S≥3.0 / A≥2.0 / B≥1.2 / C<1.2（LTV/CAC@T+180）', '见附件05'),
            ('预算调整', 'S+25% / A持平 / B-15% / C-40%', '见附件05')],
           [16, 60, 60])
save(wb, ATT, '附件04_LTV测算规则与参数.xlsx')

# ============ 附件05 评估口径与验收标准 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '三维评估框架'
fill_sheet(ws, '渠道×人群×时间窗三维评估框架',
           ['维度', '取值', '说明'],
           [('维度1·渠道', '6个：抖音信息流/天猫直通车/小红书/微信私域/线下门店/跨境渠道', '获客成本与首单AOV因渠道而异'),
            ('维度2·人群', '4个：G1孕早期/G2孕中晚期/G3 0-6月新生儿/G4 6-24月幼儿', '复购强度由人群消费周期驱动'),
            ('维度3·时间窗', '4个：T+30/T+90/T+180/T+365', '累计窗口，映射第1/3/6/12个月'),
            ('矩阵规模', '6×4×4=96个评估点（24格×4窗口）', '每格输出LTV、LTV/CAC、回收期、分层'),
            ('排序口径', '主排序=LTV/CAC@T+180（评估当期最相关窗口）；参考排序=LTV/CAC@T+365（长期价值）；回收期为约束指标', 'T+180平衡时效与成熟度'),
            ('聚合口径', '渠道/人群级指标=Σ(新客数×格LTV)÷Σ花费；混合CAC=Σ花费÷Σ新客数', '贡献总额口径，非简单平均')],
           [16, 80, 60])
ws = wb.create_sheet('分层与预算规则')
fill_sheet(ws, 'LTV分层判定与2026预算调整规则',
           ['分层', '判定条件（LTV/CAC@T+180）', '含义', '2026预算调整', '执行建议'],
           [('S', '≥3.0 且 CAC可回收', '高价值核心盘', '+25%', '加码投放，优先保供与复购运营'),
            ('A', '2.0~<3.0 且 CAC可回收', '良好次优盘', '持平', '维持预算，优化定向与素材'),
            ('B', '1.2~<2.0 且 CAC可回收', '边际盘', '-15%', '压缩低效定向，观察T+365改善'),
            ('C', '<1.2 或 T+365未回收CAC', '价值不足盘', '-40%', '收缩至保量，评估是否暂停')],
           [8, 40, 20, 14, 60])
ws = wb.create_sheet('验收清单')
fill_sheet(ws, '评估报告验收标准',
           ['编号', '验收项', '判定'],
           [('A1', '覆盖渠道×人群×时间窗三维：6渠道×4人群×4窗口=96评估点全部有数', '缺一格即不合格'),
            ('A2', 'CAC分渠道口径齐备：单格CAC、渠道混合CAC、全盘混合CAC三个层级', '缺层级即不合格'),
            ('A3', 'LTV有推导链：贡献毛利率→首单AOV→复购曲线→窗口累计→LTV/CAC→回收期', '只给结论无推导即不合格'),
            ('A4', '分层判定与阈值一致：S/A/B/C四档按附件05规则机械判定', '阈值漂移即不合格'),
            ('A5', '渠道排序与预算建议：按LTV/CAC排序给出加码/持平/收缩建议且总额勾稽', '排序缺失或总额不平即不合格'),
            ('A6', '时间窗成熟度核验：说明cohort年龄≥365天、无需折算', '缺核验即不合格'),
            ('A7', '数字可复算：报告关键数字与附件01~05一致，互相勾稽', '对不上即不合格'),
            ('A8', '边界诚实：标注人群内同质假设、复购曲线拟合来源与局限', '无局限说明扣分')],
           [8, 90, 50])
save(wb, ATT, '附件05_评估口径与验收标准.xlsx')

# ============ 交付物：LTV分层评估报告 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '评估总览'
kv_sheet(ws, f'{BRAND} · {REPORT_NO} 2024H2新客长期价值分层评估报告', [
    ('评估范围', f'cohort={COHORT_START}~{COHORT_END}完成首单签收新客{TOTAL_CUSTOMERS:,}人；获客花费¥{TOTAL_SPEND:,.0f}；评估基准日{EVAL_DATE}。'),
    ('三维口径', '渠道6×人群4×时间窗4（T+30/90/180/365），共96个评估点；LTV=贡献毛利率30%×(首单AOV+期望复购单数×复购客单价)。'),
    ('核心结论1·分层', f'LTV/CAC@T+180分层：S级{TIER_COUNT["S"]}格、A级{TIER_COUNT["A"]}格、B级{TIER_COUNT["B"]}格、C级{TIER_COUNT["C"]}格；S级集中于私域/门店/天猫精搜。'),
    ('核心结论2·排序', f'T+365渠道LTV/CAC排序：' + '＞'.join(f'{CH_RANK[i][1]["name"]}({CH_RANK[i][1]["ltv_cac_T+365"]})' for i in range(6)) + '。'),
    ('核心结论3·回收', f'唯一T+365未回收CAC的格子=抖音×G1孕早期（CAC¥{PAYBACK_NONE[0]["cac"]}，LTV@365=¥{PAYBACK_NONE[0]["ltv365"]}）；其余23格均可回收。'),
    ('核心结论4·预算', f'2026建议预算¥{TOTAL_SPEND_2026:,.0f}（较2024H2的¥{TOTAL_SPEND:,.0f}调整{pct1(TOTAL_SPEND_2026, TOTAL_SPEND) - 100:+.1f}%）：向S级加码、C级收缩。'),
    ('成熟度', '最晚首购2024-12-31距基准日380天≥365天，全部窗口100%成熟，无需折算。'),
])
ws = wb.create_sheet('人群分群定义')
fill_sheet(ws, '四个人群可执行字段与cohort规模',
           ['编码', '人群', '可执行字段', '基础客单价¥', '复购客单价¥', 'T+365复购率', '新客数', '获客花费¥'],
           [(k, name, fields, base, rep, f'{rate:.2f}', f'{BY_SEGMENT[k]["new_customers"]:,}',
             f'{BY_SEGMENT[k]["spend"]:,}') for k, name, base, rep, rate, monthly, fields in SEGMENTS],
           [8, 20, 100, 12, 12, 12, 10, 12])
ws = wb.create_sheet('渠道获客成本测算')
rows = []
for rank, (k, d) in enumerate(CH_RANK, 1):
    rows.append((rank, d['name'], d['spend'], d['new_customers'], d['blended_cac'],
                 f"{pct1(d['new_customers'], TOTAL_CUSTOMERS)}%", d['ltv_cac_T+180'], d['ltv_cac_T+365'],
                 '未回收' if d['payback_days'] is None else f'{d["payback_days"]}天'))
fill_sheet(ws, '分渠道CAC测算（按LTV/CAC@T+365降序）',
           ['排序', '渠道', '花费¥', '新客数', '混合CAC¥', '新客占比', '渠道LTV/CAC@180', '渠道LTV/CAC@365', '聚合回收期'],
           rows, [8, 26, 12, 10, 11, 10, 16, 16, 12])
ws = wb.create_sheet('三维LTV矩阵')
rows = []
for i, c in enumerate(RANK_180, 1):
    rows.append((i, c['channel'], c['segment'].split('（')[0], c['new_customers'], c['cac'],
                 c['first_aov'], c['ltv30'], c['ltv90'], c['ltv180'], c['ltv365'],
                 c['ratio180'], c['ratio365'],
                 '未回收(>365天)' if c['payback'] is None else f'{c["payback"]:.1f}', c['tier']))
fill_sheet(ws, '渠道×人群×时间窗LTV矩阵（按LTV/CAC@T+180降序；LTV单位=元/新客贡献毛利）',
           ['序', '渠道', '人群', '新客数', 'CAC¥', '首单AOV¥', 'LTV@30', 'LTV@90', 'LTV@180', 'LTV@365',
            'LTV/CAC@180', 'LTV/CAC@365', '回收期(天)', '分层'],
           rows, [6, 24, 14, 9, 9, 10, 9, 9, 9, 9, 11, 11, 12, 7])
ws = wb.create_sheet('LTV分层与回收期')
rows = []
for t in 'SABC':
    cells_t = [c for c in CELLS if c['tier'] == t]
    spend_t = sum(c['spend'] for c in cells_t)
    n_t = sum(c['new_customers'] for c in cells_t)
    contrib365 = sum(c['new_customers'] * c['ltv365'] for c in cells_t)
    rows.append((t, TIER_COUNT[t], f'{n_t:,}', f'¥{spend_t:,.0f}', f'¥{spend_t / n_t:,.2f}',
                 f'¥{contrib365:,.0f}', f'{contrib365 / spend_t:.2f}',
                 '、'.join(f"{c['channel'].split('（')[0]}×{c['segment'].split('（')[0]}" for c in cells_t)))
fill_sheet(ws, 'LTV分层汇总（按LTV/CAC@T+180判定）',
           ['分层', '格数', '新客数', '花费¥', '混合CAC¥', 'T+365贡献毛利¥', 'T+365贡献/花费', '包含单元格'],
           rows, [8, 8, 10, 12, 11, 14, 14, 100])
ws = wb.create_sheet('渠道排序与预算建议')
rows = []
for rank, (k, d) in enumerate(CH_RANK, 1):
    tm = d['tier_mix']
    rows.append((rank, d['name'], d['spend'], d['new_customers'], d['blended_cac'],
                 d['ltv_cac_T+180'], d['ltv_cac_T+365'],
                 f"S{tm['S']}/A{tm['A']}/B{tm['B']}/C{tm['C']}",
                 d['spend_2026'], f'{d["budget_delta"]:+,.0f}', f'{d["budget_delta_pct"]:+.1f}%',
                 {'1': '加码', '2': '维持偏加', '3': '维持', '4': '小幅收缩', '5': '明显收缩', '6': '收缩'}[str(rank)]))
fill_sheet(ws, '渠道排序与2026预算建议（排序=LTV/CAC@T+365降序）',
           ['排序', '渠道', '2024花费¥', '新客数', '混合CAC¥', 'LTV/CAC@180', 'LTV/CAC@365',
            'S/A/B/C格数', '2026建议¥', '预算变动¥', '变动率', '建议动作'],
           rows, [8, 26, 12, 9, 10, 11, 11, 12, 12, 11, 9, 12])
ws = wb.create_sheet('人群复购曲线')
rows = []
for m in range(1, 13):
    tag = {1: 'T+30', 3: 'T+90', 6: 'T+180', 12: 'T+365'}.get(m, '')
    rows.append([f'第{m}月' + (f'（{tag}）' if tag else '')] +
                [f'{SEG_MAP[k][4][m - 1]:.2f}' for k, *_ in SEGMENTS])
fill_sheet(ws, '人群月度复购强度曲线（人均期望复购单数/月；括号=对应评估窗口）',
           ['月份'] + [f'{k} {SEG_MAP[k][0].split("（")[0]}' for k, *_ in SEGMENTS],
           rows, [18, 12, 12, 12, 12])
ws = wb.create_sheet('时间窗成熟度')
fill_sheet(ws, '时间窗定义与成熟度核验', ['项目', '内容'],
           [('cohort', f'首购签收窗口{COHORT_START}~{COHORT_END}；最晚首购日2024-12-31。'),
            ('评估基准日', f'{EVAL_DATE}；最晚首购距基准日380天。'),
            ('窗口映射', 'T+30=第1月累计、T+90=第3月、T+180=第6月、T+365=第12月；复购曲线按自然月累计。'),
            ('成熟度核验', '全部新客首购时点距基准日≥380天>365天，T+365窗口100%成熟；无需生存分析/成熟度折算。'),
            ('未成熟处理', '若存在未满365天的新客，其T+365窗口不纳入本评估（本cohort无此情况）。'),
            ('回收期插值', '首单贡献为D0锚点，四窗口LTV为D30/90/180/365锚点，分段线性插值；首单覆盖记0天，T+365未覆盖记未回收。')],
           [16, 120])
ws = wb.create_sheet('口径与假设说明')
fill_sheet(ws, '口径、假设与局限', ['项目', '说明'],
           [('LTV口径', '贡献毛利口径（30%），非GMV口径；不含固定运营费分摊与品牌溢价。'),
            ('复购曲线', '人群月度复购强度为2024H2 cohort实测拟合的人均期望值；G1/G2含分娩后人群迁移效应（G1曲线先抑后扬）。'),
            ('人群内同质', '同人群跨渠道复购强度假设一致；渠道差异仅体现在CAC与首单AOV系数，未建模渠道对复购的影响。'),
            ('归因局限', '末次有效点击归因可能低估私域/门店的辅助触达贡献；自然流量未扫码不计入。'),
            ('外推边界', '本评估为历史cohort回溯，不直接外推2026年投放效率；预算建议基于分层规则机械生成，需结合当期成本变化复核。'),
            ('数据边界', '跨境渠道履约周期长，T+365窗口已含完整履约；退货冲回未单独建模（已含在30%贡献毛利率内）。')],
           [16, 120])
save(wb, DEL, '2024H2新客长期价值分层评估报告.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('report_no', REPORT_NO), ('brand', BRAND), ('eval_date', EVAL_DATE),
    ('cohort', OrderedDict([('start', COHORT_START), ('end', COHORT_END),
                            ('new_customers', TOTAL_CUSTOMERS), ('spend_yuan', TOTAL_SPEND),
                            ('blended_cac_yuan', r2(BLENDED_CAC)), ('first_gmv_yuan', TOTAL_FIRST_GMV)])),
    ('windows', [{'days': d, 'month': m, 'tag': t} for d, m, t in WINDOWS]),
    ('margin', MARGIN),
    ('channels', OrderedDict((k, BY_CHANNEL[k]) for k, *_ in CHANNELS)),
    ('segments', OrderedDict((k, BY_SEGMENT[k]) for k, *_ in SEGMENTS)),
    ('cells', [OrderedDict((kk, c[kk]) for kk in
                           ['channel_key', 'channel', 'seg_key', 'segment', 'spend', 'new_customers',
                            'cac', 'first_aov', 'first_gmv', 'ltv30', 'ltv90', 'ltv180', 'ltv365',
                            'ratio180', 'ratio365', 'payback', 'tier', 'spend_2026'])
              for c in CELLS]),
    ('ranking', OrderedDict([
        ('by_ratio180', [{'cell': f"{c['channel_key']}x{c['seg_key']}", 'ratio180': c['ratio180'],
                          'ratio365': c['ratio365'], 'tier': c['tier'], 'payback': c['payback']}
                         for c in RANK_180]),
        ('channel_by_ltv_cac_365', [{'channel': k, 'ltv_cac_365': d['ltv_cac_T+365'],
                                     'ltv_cac_180': d['ltv_cac_T+180'], 'blended_cac': d['blended_cac']}
                                    for k, d in CH_RANK]),
    ])),
    ('tiers', OrderedDict([
        ('counts', TIER_COUNT),
        ('S_cells', [f"{c['channel_key']}x{c['seg_key']}" for c in CELLS if c['tier'] == 'S']),
        ('C_cells', [f"{c['channel_key']}x{c['seg_key']}" for c in CELLS if c['tier'] == 'C']),
        ('payback_none', [f"{c['channel_key']}x{c['seg_key']}" for c in PAYBACK_NONE]),
        ('payback_gt180', [{'cell': f"{c['channel_key']}x{c['seg_key']}", 'payback': c['payback']}
                           for c in PAYBACK_GT180]),
    ])),
    ('budget_2026', OrderedDict([
        ('current_spend', TOTAL_SPEND), ('proposed_spend', TOTAL_SPEND_2026),
        ('delta', r2(TOTAL_SPEND_2026 - TOTAL_SPEND)),
        ('delta_pct', pct1(TOTAL_SPEND_2026, TOTAL_SPEND) - 100),
        ('by_channel', OrderedDict((k, {'spend': BY_CHANNEL[k]['spend'],
                                        'spend_2026': BY_CHANNEL[k]['spend_2026'],
                                        'delta_pct': BY_CHANNEL[k]['budget_delta_pct']})
                                  for k, *_ in CHANNELS)),
    ])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
print('TOTAL_SPEND', TOTAL_SPEND, 'CUSTOMERS', TOTAL_CUSTOMERS, 'BLENDED_CAC', r2(BLENDED_CAC))
print('TIERS', TIER_COUNT, 'PAYBACK_NONE', [f"{c['channel_key']}x{c['seg_key']}" for c in PAYBACK_NONE])
print('TOP3@365', [(f"{c['channel']}x{c['segment'].split('（')[0]}", c['ratio365'], c['tier']) for c in TOP5_365[:3]])
print('BOTTOM3@365', [(f"{c['channel']}x{c['segment'].split('（')[0]}", c['ratio365'], c['tier']) for c in BOTTOM5_365[-3:]])
print('BUDGET2026', TOTAL_SPEND_2026, 'delta%', pct1(TOTAL_SPEND_2026, TOTAL_SPEND) - 100)
for k, d in CH_RANK:
    print('CH', k, 'cac', d['blended_cac'], 'ltv/cac@180', d['ltv_cac_T+180'], '@365', d['ltv_cac_T+365'],
          'pb', d['payback_days'], 'mix', d['tier_mix'], '2026', d['spend_2026'], f"{d['budget_delta_pct']:+.1f}%")
