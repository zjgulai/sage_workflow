#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037464602775338 制定店铺流量计划（P2 meta_hit=false）
# 场景：棉朵BloomBaby618后夏季平销期流量结构诊断与调优；关键数字均机械重算。
import json, os, sys
from collections import OrderedDict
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
BRAND = '棉朵BloomBaby'
BASE_PERIOD = '2026-04-13~2026-06-07（W16~W23）'
PLAN_PERIOD = '2026-06-29~2026-08-23（W27~W34）'
DECISION_DATE = '2026-06-26'
TOTAL_UV = 1680000
CONTRIBUTION_MARGIN_RATE = 0.36
def r2(x):
    return round(x + 1e-9, 2)
def r3(x):
    return round(x + 1e-9, 3)
def pct1(a, b):
    return round(a / b * 100 + 1e-9, 1)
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
    fill_sheet(ws, title, ['项目', '内容'], rows, [22, 125])
def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path
# ============ 渠道底账 ============
# 字段：组、子渠道、基线UV、订单、客单价、目标UV、订单、客单价、基线媒体费、目标媒体费、基线新客单、目标新客单、漏斗六率。
CHANNELS = [
    dict(group='搜索', name='自然搜索', uv=445200, orders=21370, aov=136.0, target_uv=504000, target_orders=24696, target_aov=138.0, media=0.0, target_media=0.0, new=9616, target_new=11113, detail=78.0, cart=9.5, bounce=32.0, target_detail=81.0, target_cart=10.2, target_bounce=29.0),
    dict(group='搜索', name='搜索广告', uv=210000, orders=7770, aov=132.0, target_uv=201600, target_orders=7660, target_aov=134.0, media=315000.0, target_media=282240.0, new=3264, target_new=3217, detail=74.0, cart=8.3, bounce=35.0, target_detail=76.0, target_cart=8.8, target_bounce=33.0),
    dict(group='推荐', name='自然推荐', uv=386400, orders=8114, aov=128.0, target_uv=352800, target_orders=8114, target_aov=130.0, media=0.0, target_media=0.0, new=4057, target_new=4057, detail=61.0, cart=5.2, bounce=48.0, target_detail=66.0, target_cart=6.0, target_bounce=44.0),
    dict(group='推荐', name='付费推荐', uv=252000, orders=4536, aov=124.0, target_uv=168000, target_orders=3360, target_aov=126.0, media=226800.0, target_media=142800.0, new=2449, target_new=1714, detail=52.0, cart=3.8, bounce=56.0, target_detail=57.0, target_cart=4.5, target_bounce=51.0),
    dict(group='内容', name='短视频', uv=117600, orders=3939, aov=142.0, target_uv=151200, target_orders=5140, target_aov=144.0, media=94080.0, target_media=120960.0, new=2166, target_new=2827, detail=68.0, cart=7.1, bounce=44.0, target_detail=72.0, target_cart=7.6, target_bounce=40.0),
    dict(group='内容', name='直播', uv=67200, orders=2688, aov=158.0, target_uv=84000, target_orders=3360, target_aov=160.0, media=53760.0, target_media=67200.0, new=1290, target_new=1613, detail=82.0, cart=10.8, bounce=31.0, target_detail=84.0, target_cart=11.2, target_bounce=29.0),
    dict(group='内容', name='图文种草', uv=33600, orders=1010, aov=145.0, target_uv=67200, target_orders=2083, target_aov=147.0, media=26880.0, target_media=53760.0, new=566, target_new=1156, detail=72.0, cart=7.8, bounce=41.0, target_detail=76.0, target_cart=8.2, target_bounce=38.0),
    dict(group='私域', name='会员私域', uv=100800, orders=5544, aov=149.0, target_uv=100800, target_orders=5544, target_aov=151.0, media=0.0, target_media=0.0, new=1386, target_new=1663, detail=84.0, cart=11.5, bounce=28.0, target_detail=85.0, target_cart=11.8, target_bounce=27.0),
    dict(group='直接/其他', name='直接访问及其他', uv=67200, orders=1747, aov=131.0, target_uv=50400, target_orders=1310, target_aov=133.0, media=0.0, target_media=0.0, new=803, target_new=590, detail=65.0, cart=6.2, bounce=43.0, target_detail=66.0, target_cart=6.4, target_bounce=41.0),
]
for c in CHANNELS:
    c['gmv'] = c['orders'] * c['aov']
    c['target_gmv'] = c['target_orders'] * c['target_aov']
    c['cvr'] = c['orders'] / c['uv'] * 100
    c['target_cvr'] = c['target_orders'] / c['target_uv'] * 100
GROUPS = ['搜索', '推荐', '内容', '私域', '直接/其他']
def aggregate(target=False):
    suffix = 'target_' if target else ''
    out = {}
    for g in GROUPS:
        rows = [c for c in CHANNELS if c['group'] == g]
        out[g] = {
            'uv': sum(c[suffix + 'uv'] for c in rows),
            'orders': sum(c[suffix + 'orders'] for c in rows),
            'gmv': sum(c[suffix + 'gmv'] for c in rows),
            'media': sum(c[suffix + 'media'] for c in rows),
            'new': sum(c[suffix + 'new'] for c in rows),
        }
        out[g]['cvr'] = out[g]['orders'] / out[g]['uv'] * 100
        out[g]['aov'] = out[g]['gmv'] / out[g]['orders']
    return out
BASE_G = aggregate(False)
TARGET_G = aggregate(True)
TOTALS = {
    'uv': sum(c['uv'] for c in CHANNELS), 'orders': sum(c['orders'] for c in CHANNELS),
    'gmv': sum(c['gmv'] for c in CHANNELS), 'media': sum(c['media'] for c in CHANNELS),
    'new': sum(c['new'] for c in CHANNELS),
    'target_uv': sum(c['target_uv'] for c in CHANNELS), 'target_orders': sum(c['target_orders'] for c in CHANNELS),
    'target_gmv': sum(c['target_gmv'] for c in CHANNELS), 'target_media': sum(c['target_media'] for c in CHANNELS),
    'target_new': sum(c['target_new'] for c in CHANNELS),
}
TOTALS['cvr'] = TOTALS['orders'] / TOTALS['uv'] * 100
TOTALS['aov'] = TOTALS['gmv'] / TOTALS['orders']
TOTALS['target_cvr'] = TOTALS['target_orders'] / TOTALS['target_uv'] * 100
TOTALS['target_aov'] = TOTALS['target_gmv'] / TOTALS['target_orders']
PAID_UV_BASE = 210000 + 252000
PAID_UV_TARGET = 201600 + 168000
PAID_DEP_BASE = PAID_UV_BASE / TOTAL_UV * 100
PAID_DEP_TARGET = PAID_UV_TARGET / TOTAL_UV * 100
def weighted_rate(field, target=False):
    uv_key = 'target_uv' if target else 'uv'
    return sum(c[uv_key] * c[field] for c in CHANNELS) / sum(c[uv_key] for c in CHANNELS)
FUNNEL = {
    'detail_base': weighted_rate('detail'), 'cart_base': weighted_rate('cart'), 'bounce_base': weighted_rate('bounce'),
    'detail_target': weighted_rate('target_detail', True), 'cart_target': weighted_rate('target_cart', True),
    'bounce_target': weighted_rate('target_bounce', True),
}
CONTENT_NEW_BASE = BASE_G['内容']['new']
CONTENT_NEW_TARGET = TARGET_G['内容']['new']
CONTENT_NEW_CONTRIB_BASE = CONTENT_NEW_BASE / TOTALS['new'] * 100
CONTENT_NEW_CONTRIB_TARGET = CONTENT_NEW_TARGET / TOTALS['target_new'] * 100
# 搜索词型：词型、基线UV、基线订单、目标UV、目标订单。
SEARCH_TERMS = [
    ('品牌词', 275184, 13104, 254016, 13280),
    ('品类词', 196560, 9205, 218736, 10320),
    ('场景/问题词', 124488, 4846, 169344, 6384),
    ('竞品/替代词', 58968, 1985, 63504, 2372),
]
# 推荐明细：类型、版位/人群、基线UV、订单、目标UV、订单。
RECO_DETAIL = [
    ('自然推荐版位', '首页猜你喜欢', 210000, 4410, 168000, 3528),
    ('自然推荐版位', '详情页推荐', 118000, 2596, 126000, 3024),
    ('自然推荐版位', '购中/购后推荐', 58400, 1108, 58800, 1562),
    ('付费推荐人群', '相似人群扩展', 126000, 2016, 58800, 1058),
    ('付费推荐人群', '类目兴趣人群', 84000, 1680, 75600, 1598),
    ('付费推荐人群', '店铺行为再营销', 42000, 840, 33600, 704),
]
# 内容排产：类型、基线条数、目标条数、单位成本、周产能上限。
CONTENT_PROD = [
    ('短视频', 24, 48, 900.0, 7),
    ('直播', 24, 40, 500.0, 6),
    ('图文种草', 24, 64, 350.0, 9),
]
ACTIONS = [
    ('A01', '搜索长尾词库与12个承接页改造', '搜索运营', '场景词库+关键词/类目/落地页映射', 28000.0, '自然搜索UV+58,800，转化率4.800%→4.900%'),
    ('A02', 'SEM否词与投放结构重构', '搜索运营/投放', '否定低效泛词，压缩低效品牌防守词', 8000.0, '搜索广告UV-8,400，费用-32,760元'),
    ('A03', '推荐低效人群冻结与素材A/B', '推荐投放', '冻结低质相似人群，保留高意向再营销', 18000.0, '付费推荐UV-84,000，费用-84,000元'),
    ('A04', '短视频内容矩阵扩产', '内容团队', '新增24件；目标48件=8周×6件，增量成本24×900元', 21600.0, '短视频UV+33,600，订单+1,201'),
    ('A05', '直播日播栏目化', '内容团队/直播运营', '新增16场；目标40场=8周×5场，增量成本16×500元', 8000.0, '直播UV+16,800，订单+672'),
    ('A06', '图文种草与搜索联动', '内容团队', '新增40篇；目标64篇=8周×8篇，增量成本40×350元', 14000.0, '图文UV+33,600，订单+1,073'),
    ('A07', '私域承接与复购链路', '私域运营', '内容新客/高意向未购/低效点击三层承接', 9600.0, '私域客单价149→151元'),
    ('A08', '实验测量与BI看板', '数据分析', '渠道结构、漏斗、费用、新客日报与实验归档', 7200.0, '保障9项门禁可按日监控'),
]
ACTION_COST = sum(a[4] for a in ACTIONS)
# ============ 机械勾稽断言 ============
assert TOTALS['uv'] == TOTAL_UV and TOTALS['target_uv'] == TOTAL_UV
assert TOTALS['orders'] == 56718 and TOTALS['gmv'] == 7718421
assert TOTALS['target_orders'] == 61267 and TOTALS['target_gmv'] == 8508003
assert TOTALS['media'] == 716520 and TOTALS['target_media'] == 666960
assert TOTALS['new'] == 25597 and TOTALS['target_new'] == 27950
assert sum(x[1] for x in SEARCH_TERMS) == BASE_G['搜索']['uv']
assert sum(x[2] for x in SEARCH_TERMS) == BASE_G['搜索']['orders']
assert sum(x[3] for x in SEARCH_TERMS) == TARGET_G['搜索']['uv']
assert sum(x[4] for x in SEARCH_TERMS) == TARGET_G['搜索']['orders']
assert sum(x[2] for x in RECO_DETAIL[:3]) == 386400 and sum(x[3] for x in RECO_DETAIL[:3]) == 8114
assert sum(x[4] for x in RECO_DETAIL[:3]) == 352800 and sum(x[5] for x in RECO_DETAIL[:3]) == 8114
assert sum(x[2] for x in RECO_DETAIL[3:]) == 252000 and sum(x[3] for x in RECO_DETAIL[3:]) == 4536
assert sum(x[4] for x in RECO_DETAIL[3:]) == 168000 and sum(x[5] for x in RECO_DETAIL[3:]) == 3360
assert ACTION_COST == 114400
GMV_INC = TOTALS['target_gmv'] - TOTALS['gmv']
ORDER_INC = TOTALS['target_orders'] - TOTALS['orders']
MEDIA_SAVING = TOTALS['media'] - TOTALS['target_media']
MIX_GMV_EXACT = sum(c['target_uv'] * (c['orders'] / c['uv']) * c['aov'] for c in CHANNELS)
STRUCTURE_CONTRIB = round(MIX_GMV_EXACT - TOTALS['gmv'])
EFFICIENCY_CONTRIB = GMV_INC - STRUCTURE_CONTRIB
INCREMENTAL_MARGIN = GMV_INC * CONTRIBUTION_MARGIN_RATE
TOTAL_BENEFIT = INCREMENTAL_MARGIN + MEDIA_SAVING
NET_BENEFIT = TOTAL_BENEFIT - ACTION_COST
BENEFIT_COST_RATIO = TOTAL_BENEFIT / ACTION_COST
MEDIA_ROI_BASE = TOTALS['gmv'] / TOTALS['media']
MEDIA_ROI_TARGET = TOTALS['target_gmv'] / TOTALS['target_media']
# ============ 附件01 平销期流量底账与结构基线 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '渠道转化底账'
rows = [(c['group'], c['name'], c['uv'], pct1(c['uv'], TOTAL_UV), c['orders'], r3(c['cvr']), c['aov'], c['gmv'], c['media'], c['new'], c['detail'], c['cart'], c['bounce']) for c in CHANNELS]
rows.append(('合计', '全店', TOTALS['uv'], 100.0, TOTALS['orders'], r3(TOTALS['cvr']), r2(TOTALS['aov']), TOTALS['gmv'], TOTALS['media'], TOTALS['new'], r2(FUNNEL['detail_base']), r3(FUNNEL['cart_base']), r2(FUNNEL['bounce_base'])))
fill_sheet(ws, f'{BRAND} · 基线8周渠道转化底账（{BASE_PERIOD}）',
           ['渠道组', '子渠道', 'UV', 'UV占比%', '订单', '转化率%', '客单价元', 'GMV元', '媒体费用元', '新客订单', '详情页到达率%', '加购率%', '跳出率%'], rows,
           [12, 18, 12, 10, 10, 10, 11, 13, 13, 11, 14, 10, 10])
ws = wb.create_sheet('目标结构测算')
rows = [(c['group'], c['name'], c['uv'], c['target_uv'], c['target_uv'] - c['uv'], c['orders'], c['target_orders'], c['target_orders'] - c['orders'], r3(c['cvr']), r3(c['target_cvr']), c['aov'], c['target_aov'], c['gmv'], c['target_gmv'], c['target_gmv'] - c['gmv']) for c in CHANNELS]
rows.append(('合计', '全店', TOTALS['uv'], TOTALS['target_uv'], 0, TOTALS['orders'], TOTALS['target_orders'], ORDER_INC, r3(TOTALS['cvr']), r3(TOTALS['target_cvr']), r2(TOTALS['aov']), r2(TOTALS['target_aov']), TOTALS['gmv'], TOTALS['target_gmv'], GMV_INC))
fill_sheet(ws, '目标8周等效盘测算（总UV保持1,680,000）',
           ['渠道组', '子渠道', '基线UV', '目标UV', 'UV增量', '基线订单', '目标订单', '订单增量', '基线转化率%', '目标转化率%', '基线客单价', '目标客单价', '基线GMV', '目标GMV', 'GMV增量'], rows,
           [11, 18, 11, 11, 10, 11, 11, 10, 13, 13, 11, 11, 13, 13, 12])
ws = wb.create_sheet('渠道组结构基线')
rows = []
for g in GROUPS:
    b, t = BASE_G[g], TARGET_G[g]
    rows.append((g, b['uv'], pct1(b['uv'], TOTAL_UV), b['orders'], r3(b['cvr']), r2(b['aov']), b['gmv'], t['uv'], pct1(t['uv'], TOTAL_UV), t['orders'], r3(t['cvr']), r2(t['aov']), t['gmv']))
rows.append(('合计', TOTALS['uv'], 100.0, TOTALS['orders'], r3(TOTALS['cvr']), r2(TOTALS['aov']), TOTALS['gmv'], TOTALS['target_uv'], 100.0, TOTALS['target_orders'], r3(TOTALS['target_cvr']), r2(TOTALS['target_aov']), TOTALS['target_gmv']))
fill_sheet(ws, '渠道组基线与目标汇总', ['渠道组', '基线UV', '基线占比%', '基线订单', '基线转化率%', '基线客单价', '基线GMV', '目标UV', '目标占比%', '目标订单', '目标转化率%', '目标客单价', '目标GMV'], rows,
           [12, 12, 11, 11, 13, 12, 13, 12, 11, 11, 13, 12, 13])
ws = wb.create_sheet('周度趋势')
week_uv = [204000, 207000, 210000, 213000, 207000, 210000, 216000, 213000]
def allocate(total, weights):
    total = int(round(total))
    raw = [total * w / sum(weights) for w in weights]
    base = [int(x) for x in raw]
    for i in sorted(range(len(weights)), key=lambda x: raw[x] - base[x], reverse=True)[:total - sum(base)]:
        base[i] += 1
    return base
week_orders = allocate(TOTALS['orders'], week_uv)
week_gmv = allocate(TOTALS['gmv'], week_uv)
WEEK_UV_MEAN = sum(week_uv) / len(week_uv)
WEEK_UV_CV = (sum((x - WEEK_UV_MEAN) ** 2 for x in week_uv) / len(week_uv)) ** 0.5 / WEEK_UV_MEAN * 100
rows = []
start = date(2026, 4, 13)
for i, (uv, orders, gmv) in enumerate(zip(week_uv, week_orders, week_gmv)):
    s = start + timedelta(days=i * 7)
    rows.append((f'W{16+i}', f'{s:%Y-%m-%d}~{s + timedelta(days=6):%Y-%m-%d}', uv, orders, gmv, r3(orders / uv * 100), r2(gmv / orders), r2(uv / WEEK_UV_MEAN * 100)))
fill_sheet(ws, '基线周度趋势（无大促脉冲）', ['周次', '日期', 'UV', '订单', 'GMV元', '转化率%', '客单价元', 'UV指数（均值=100）'], rows,
           [10, 24, 12, 10, 13, 10, 11, 18])
ws = wb.create_sheet('口径说明')
kv_sheet(ws, '数据口径与边界', [
    ('基线期', BASE_PERIOD + '，8周平销期。'),
    ('计划期', f'{PLAN_PERIOD}，618后夏季平销期8周；2026-06-08~2026-06-28覆盖618活动期与恢复期，不纳入本题日常口径；本方案不使用大促权重；周度UV指数{min(week_uv) / WEEK_UV_MEAN * 100:.1f}~{max(week_uv) / WEEK_UV_MEAN * 100:.1f}、变异系数{WEEK_UV_CV:.2f}%，作为平销期季节平稳依据。'),
    ('归因口径', 'last-click渠道归因；内容新客贡献用于补充价值判断，不与直接订单重复加总。'),
    ('GMV链', 'GMV=UV×转化率×客单价；转化率=订单/UV，客单价=GMV/订单。'),
    ('目标口径', '目标为同等1,680,000 UV规模下的8周等效盘，用于隔离结构调优效果；直接及其他下降是可识别外链和内容点击重新归因，不是主动切断直接访问。'),
    ('付费依赖', '付费依赖=（搜索广告UV+付费推荐UV）/全店UV；内容加热费用计入媒体费用，但不计入该硬付费UV口径。'),
])
save(wb, ATT, '附件01_平销期流量底账与结构基线.xlsx')
# ============ 附件02 搜索推荐内容诊断明细 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '搜索词型结构'
rows = [(name, uv, pct1(uv, BASE_G['搜索']['uv']), orders, r3(orders / uv * 100), tuv, pct1(tuv, TARGET_G['搜索']['uv']), torders, r3(torders / tuv * 100)) for name, uv, orders, tuv, torders in SEARCH_TERMS]
rows.append(('合计', BASE_G['搜索']['uv'], 100.0, BASE_G['搜索']['orders'], r3(BASE_G['搜索']['cvr']), TARGET_G['搜索']['uv'], 100.0, TARGET_G['搜索']['orders'], r3(TARGET_G['搜索']['cvr'])))
fill_sheet(ws, '搜索词型结构与目标', ['词型', '基线UV', '基线UV占比%', '基线订单', '基线转化率%', '目标UV', '目标UV占比%', '目标订单', '目标转化率%'], rows,
           [18, 12, 13, 11, 13, 12, 13, 11, 13])
ws = wb.create_sheet('推荐版位人群')
rows = [(typ, name, uv, orders, r3(orders / uv * 100), tuv, torders, r3(torders / tuv * 100), tuv - uv, torders - orders) for typ, name, uv, orders, tuv, torders in RECO_DETAIL]
fill_sheet(ws, '推荐版位与人群效率', ['类型', '版位/人群', '基线UV', '基线订单', '基线转化率%', '目标UV', '目标订单', '目标转化率%', 'UV变化', '订单变化'], rows,
           [16, 20, 12, 11, 13, 12, 11, 13, 11, 11])
ws = wb.create_sheet('内容矩阵')
content_rows = []
for name, base_qty, target_qty, unit_cost, cap in CONTENT_PROD:
    c = next(x for x in CHANNELS if x['name'] == name)
    content_rows.append((name, base_qty, target_qty, target_qty // 8, cap, round((target_qty / 8) / cap * 100, 1), unit_cost, (target_qty - base_qty) * unit_cost, c['uv'], c['target_uv'], c['orders'], c['target_orders'], c['gmv'], c['target_gmv']))
fill_sheet(ws, '内容生产矩阵与流量结果', ['内容类型', '基线8周产量', '目标8周产量', '目标周产量', '周产能上限', '产能利用率%', '单位成本元', '增量行动成本元', '基线UV', '目标UV', '基线订单', '目标订单', '基线GMV', '目标GMV'], content_rows,
           [14, 13, 13, 11, 11, 12, 11, 14, 11, 11, 11, 11, 13, 13])
ws = wb.create_sheet('新客与漏斗')
rows = [(c['group'], c['name'], c['orders'], c['new'], r2(c['new'] / c['orders'] * 100), c['target_orders'], c['target_new'], r2(c['target_new'] / c['target_orders'] * 100), c['detail'], c['cart'], c['bounce'], c['target_detail'], c['target_cart'], c['target_bounce']) for c in CHANNELS]
rows.append(('合计', '全店', TOTALS['orders'], TOTALS['new'], r2(TOTALS['new'] / TOTALS['orders'] * 100), TOTALS['target_orders'], TOTALS['target_new'], r2(TOTALS['target_new'] / TOTALS['target_orders'] * 100), r2(FUNNEL['detail_base']), r3(FUNNEL['cart_base']), r2(FUNNEL['bounce_base']), r2(FUNNEL['detail_target']), r3(FUNNEL['cart_target']), r2(FUNNEL['bounce_target'])))
fill_sheet(ws, '新客订单与承接漏斗', ['渠道组', '子渠道', '基线订单', '基线新客订单', '新客占比%', '目标订单', '目标新客订单', '目标新客占比%', '基线详情页到达%', '基线加购%', '基线跳出%', '目标详情页到达%', '目标加购%', '目标跳出%'], rows,
           [11, 18, 10, 13, 11, 10, 13, 13, 15, 11, 11, 15, 11, 11])
ws = wb.create_sheet('诊断摘要')
kv_sheet(ws, '搜索/推荐/内容核心诊断', [
    ('搜索', '品牌词占搜索UV 42.0%、占搜索订单44.97%，场景/问题词仅占19.0%；目标是品牌词降至36.0%、场景/问题词升至24.0%。'),
    ('推荐', '推荐转化率1.982%，付费推荐转化率1.80%；收缩首页泛曝光和低质相似人群，保留详情页推荐与高意向再营销。'),
    ('内容', f'内容订单7,637单中4,022单为新客，新客占比52.66%；内容贡献全部新客订单的{CONTENT_NEW_CONTRIB_BASE:.2f}%，目标提升至{CONTENT_NEW_CONTRIB_TARGET:.2f}%。'),
    ('漏斗', f'详情页到达率{FUNNEL["detail_base"]:.2f}%、加购率{FUNNEL["cart_base"]:.3f}%、跳出率{FUNNEL["bounce_base"]:.2f}%，均未达健康线。'),
])
save(wb, ATT, '附件02_搜索推荐内容诊断明细.xlsx')
# ============ 附件03 健康度规则与目标带 ============
BANDS = {'搜索': (38.0, 45.0), '推荐': (28.0, 34.0), '内容': (15.0, 20.0), '私域': (5.0, 8.0), '直接/其他': (3.0, 5.0)}
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '结构健康目标带'
rows = []
for g in GROUPS:
    low, high = BANDS[g]
    share = pct1(BASE_G[g]['uv'], TOTAL_UV)
    if share < low:
        status = f'低于下限{low - share:.1f}个百分点'
    elif share > high:
        status = f'超出上限{share - high:.1f}个百分点'
    else:
        status = '区间内'
    rows.append((g, low, high, share, status, pct1(TARGET_G[g]['uv'], TOTAL_UV), '目标区间内'))
fill_sheet(ws, '流量结构健康目标带', ['渠道组', '健康下限%', '健康上限%', '基线占比%', '基线判定', '目标占比%', '目标判定'], rows,
           [12, 11, 11, 11, 24, 11, 14])
ws = wb.create_sheet('健康指标规则')
health_rows = [
    ('整体转化率', r3(TOTALS['cvr']), '≥3.60%', r3(TOTALS['target_cvr']), '基线低于下限0.224个百分点'),
    ('付费流量依赖度', r2(PAID_DEP_BASE), '≤24.0%', r2(PAID_DEP_TARGET), '基线超出上限3.5个百分点'),
    ('详情页到达率', r2(FUNNEL['detail_base']), '≥72.0%', r2(FUNNEL['detail_target']), '基线低于下限3.13个百分点'),
    ('加购率', r3(FUNNEL['cart_base']), '≥8.0%', r3(FUNNEL['cart_target']), '基线低于下限0.656个百分点'),
    ('跳出率', r2(FUNNEL['bounce_base']), '≤38.0%', r2(FUNNEL['bounce_target']), '基线超出上限2.84个百分点'),
    ('内容新客订单贡献', r2(CONTENT_NEW_CONTRIB_BASE), '≥18.0%', r2(CONTENT_NEW_CONTRIB_TARGET), '基线低于下限2.29个百分点'),
    ('GMV/媒体费用', r2(MEDIA_ROI_BASE), '≥12.0', r2(MEDIA_ROI_TARGET), '基线低于目标效率线'),
]
fill_sheet(ws, '健康指标阈值与当前判定', ['指标', '基线值', '健康规则', '目标值', '判定说明'], health_rows, [22, 14, 16, 14, 52])
ws = wb.create_sheet('计算口径')
kv_sheet(ws, '计算口径与分解规则', [
    ('GMV分解链', 'GMV=UV×转化率×客单价；渠道和全店都必须分别闭合。'),
    ('付费依赖', '(搜索广告UV+付费推荐UV)/全店UV；基线=(210,000+252,000)/1,680,000=27.5%。'),
    ('结构迁移贡献', '把目标UV代入基线子渠道转化率和客单价，再减去基线GMV。'),
    ('效率贡献', '目标GMV-结构迁移GMV；包含承接效率、转化率和客单价改善。'),
    ('新客贡献', '内容新客订单/全店新客订单；用于衡量内容拉新资产，不与last-click订单重复加总。'),
    ('贡献毛利', '增量GMV×36%；该口径未扣媒体费用和行动成本，因此媒体费用节约另列。'),
])
ws = wb.create_sheet('增量分解')
fill_sheet(ws, '结构迁移与效率提升分解', ['步骤', 'GMV元', '较基线增量元', '解释'],
           [('基线', TOTALS['gmv'], 0, '9个子渠道实际汇总'),
            ('结构迁移盘', round(MIX_GMV_EXACT), STRUCTURE_CONTRIB, '目标UV×基线转化率×基线客单价；四舍五入到元'),
            ('目标盘', TOTALS['target_gmv'], GMV_INC, '目标UV×目标转化率×目标客单价'),
            ('效率与客单价贡献', '-', EFFICIENCY_CONTRIB, '目标盘-结构迁移盘；与结构贡献合计等于789,582元')],
           [22, 16, 16, 82])
save(wb, ATT, '附件03_健康度规则与目标带.xlsx')
# ============ 附件04 调优动作库与资源约束 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '调优动作库'
fill_sheet(ws, '8项调优动作与责任分工', ['动作编号', '动作', '责任方', '交付物/口径', '外部增量成本元', '预期影响'], ACTIONS,
           [10, 34, 20, 54, 15, 58])
ws = wb.create_sheet('内容产能约束')
rows = []
for name, base_qty, target_qty, unit_cost, cap in CONTENT_PROD:
    weekly = target_qty / 8
    rows.append((name, base_qty, target_qty, weekly, cap, r2(weekly / cap * 100), unit_cost, (target_qty - base_qty) * unit_cost, '未超产能；W27须先完成选题与素材预审'))
fill_sheet(ws, '内容排产与产能约束', ['内容类型', '基线8周产量', '目标8周产量', '目标周产量', '周产能上限', '产能利用率%', '单位成本元', '增量成本元', '约束结论'], rows,
           [14, 13, 13, 11, 11, 12, 11, 12, 56])
ws = wb.create_sheet('媒体费用迁移')
media_rows = []
for name in ['搜索广告', '付费推荐', '短视频', '直播', '图文种草']:
    c = next(x for x in CHANNELS if x['name'] == name)
    media_rows.append((name, c['media'], c['target_media'], c['target_media'] - c['media'], r3(c['media'] / c['uv']), r3(c['target_media'] / c['target_uv']), c['uv'], c['target_uv']))
media_rows.append(('合计', TOTALS['media'], TOTALS['target_media'], TOTALS['target_media'] - TOTALS['media'], r3(TOTALS['media'] / TOTAL_UV), r3(TOTALS['target_media'] / TOTAL_UV), TOTAL_UV, TOTAL_UV))
fill_sheet(ws, '媒体费用迁移闭环', ['渠道', '基线费用元', '目标费用元', '费用变化元', '基线单位UV成本', '目标单位UV成本', '基线UV', '目标UV'], media_rows,
           [16, 14, 14, 13, 15, 15, 12, 12])
ws = wb.create_sheet('经济性测算')
kv_sheet(ws, '增量收益、成本与净收益闭环', [
    ('GMV增量', f'{GMV_INC:,.0f}元=目标{TOTALS["target_gmv"]:,.0f}元-基线{TOTALS["gmv"]:,.0f}元。'),
    ('贡献毛利', f'{INCREMENTAL_MARGIN:,.2f}元={GMV_INC:,.0f}×36%。'),
    ('媒体费用节约', f'{MEDIA_SAVING:,.0f}元={TOTALS["media"]:,.0f}-{TOTALS["target_media"]:,.0f}。'),
    ('增量行动成本', f'{ACTION_COST:,.0f}元=28,000+8,000+18,000+21,600+8,000+14,000+9,600+7,200。'),
    ('总收益', f'{TOTAL_BENEFIT:,.2f}元=贡献毛利{INCREMENTAL_MARGIN:,.2f}+媒体节约{MEDIA_SAVING:,.0f}。'),
    ('净收益', f'{NET_BENEFIT:,.2f}元=总收益{TOTAL_BENEFIT:,.2f}-行动成本{ACTION_COST:,.0f}。'),
    ('收益成本比', f'{BENEFIT_COST_RATIO:.2f}=总收益{TOTAL_BENEFIT:,.2f}/行动成本{ACTION_COST:,.0f}。'),
    ('媒体效率', f'GMV/媒体费用从{MEDIA_ROI_BASE:.2f}升至{MEDIA_ROI_TARGET:.2f}。'),
])
save(wb, ATT, '附件04_调优动作库与资源约束.xlsx')
# ============ 附件05 八周排期与监控门禁 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '八周排期'
plan_rows = [
    ('W27', '2026-06-29~2026-07-05', '基线复核与启动', '复核底账；冻结低质相似人群；完成搜索场景词库和12个承接页需求', '词库/人群清单/实验方案齐备'),
    ('W28', '2026-07-06~2026-07-12', '搜索承接与素材实验', '上线首批搜索承接页；启动推荐素材A/B；短视频首轮6件上线', '搜索承接页上线≥6个；实验样本达标'),
    ('W29', '2026-07-13~2026-07-19', '内容第一轮放量', '短视频、直播、图文达到目标周排产；上线私域承接链路', '内容UV占比较基线提升≥1.5个百分点'),
    ('W30', '2026-07-20~2026-07-26', '低效流量压缩', '继续压缩付费推荐和SEM低效词；复盘首轮内容转化', '付费依赖≤25.5%；跳出率不高于39.5%'),
    ('W31', '2026-07-27~2026-08-02', '结构中期冲刺', '放大获胜素材和高效词；完成第二轮落地页迭代', '整体转化率≥3.45%；详情页到达率≥70%'),
    ('W32', '2026-08-03~2026-08-09', '中期结构复核', '复核五组占比、费用、新客和漏斗；决定是否继续放量', '推荐≤34%、内容≥15%或给出纠偏计划'),
    ('W33', '2026-08-10~2026-08-16', '高效组合固化', '固化高效关键词、人群、素材和内容栏目；关闭低效实验', 'GMV/媒体费用≥11.5；内容新客贡献≥17%'),
    ('W34', '2026-08-17~2026-08-23', '收尾复盘', '形成日常流量基线复盘；沉淀下阶段日常健康基线，不做大促预算倒推', '9项门禁复盘与净收益复核完成'),
]
fill_sheet(ws, 'W27~W34八周执行排期', ['周次', '日期', '阶段重点', '关键动作', '阶段门禁'], plan_rows, [9, 24, 20, 78, 52])
ws = wb.create_sheet('实验矩阵')
exp_rows = [
    ('E01', '搜索场景词承接页', '原类目列表页 vs 场景化承接页', '详情页到达率/加购率/搜索转化率', '样本UV≥30,000且 uplift显著'),
    ('E02', '推荐素材结构', '单品卖点素材 vs 母婴场景解决方案素材', '点击率/详情页到达率/跳出率', '每版位至少2组素材'),
    ('E03', '短视频内容钩子', '功能演示 vs 育儿问题前置', '完播率/进店率/新客订单占比', '每周6件中至少2件测试'),
    ('E04', '直播栏目化', '促销口播 vs 育儿知识+商品演示', '观看-进店率/直播转化率/客单价', '每周5场固定栏目'),
    ('E05', '私域承接链路', '优惠券直推 vs 试用装+育儿内容分层', '入会率/复购率/客单价', '新客与未购人群分流'),
]
fill_sheet(ws, 'A/B实验与测量矩阵', ['实验编号', '实验主题', '对照设计', '核心指标', '样本/门禁'], exp_rows, [10, 24, 50, 42, 44])
ws = wb.create_sheet('KPI门禁')
kpi_rows = [
    ('KPI-01推荐UV占比', '推荐UV/全店UV', '≤34%', '周报', '连续3天>34%继续压缩付费推荐'),
    ('KPI-02内容UV占比', '内容UV/全店UV', '≥15%', '周报', '连续3天<15%暂停低效内容并替换素材'),
    ('KPI-03付费流量依赖度', '(搜索广告UV+付费推荐UV)/全店UV', '≤24%', '日报', '>24%不得新增付费预算'),
    ('KPI-04整体转化率', '订单/UV', '≥3.60%', '日报', '<3.45%暂停扩量并检查承接'),
    ('KPI-05详情页到达率', '详情页UV/进店UV', '≥72%', '日报', '<70%回退落地页'),
    ('KPI-06加购率', '加购人数/UV', '≥8.0%', '日报', '<7.5%先改承接再放量'),
    ('KPI-07跳出率', '跳出UV/进店UV', '≤38%', '日报', '>39%冻结对应素材'),
    ('KPI-08GMV/媒体费用', 'GMV/媒体费用', '≥12.0', '周报', '<11.5暂停低ROI渠道'),
    ('KPI-09内容新客贡献', '内容新客订单/全店新客订单', '≥18%', '周报', '<17%调整内容选题与人群'),
]
fill_sheet(ws, '九项监控KPI与门禁', ['KPI', '公式/口径', '目标阈值', '频率', '越线动作'], kpi_rows, [24, 48, 16, 10, 58])
ws = wb.create_sheet('风险回退')
risk_rows = [
    ('内容UV达标但加购率<7.5%', '暂停内容放量48小时；替换落地页和商品卡；保留高质量直播栏目', '内容团队+数据分析'),
    ('搜索转化率<4.30%', '暂停长尾词扩量；回看搜索词—落地页匹配；恢复高效品类词', '搜索运营'),
    ('推荐GMV下滑且全店GMV连续5天<基线92%', '恢复高意向再营销人群；不恢复低质相似人群', '推荐投放'),
    ('付费依赖连续3天>24%', '冻结新增付费预算；优先使用自然搜索与内容存量素材', '增长运营'),
    ('内容产能延误', '优先保短视频和直播；图文降频但不降低落地页质量', '内容团队'),
    ('净收益预测转负', '停止新增行动成本；复核A01~A08优先级并保留已验证高效动作', '增长运营+财务'),
]
fill_sheet(ws, '风险触发与回退动作', ['触发条件', '回退/纠偏动作', '责任方'], risk_rows, [52, 82, 24])
save(wb, ATT, '附件05_八周排期与监控门禁.xlsx')
# ============ 交付物：日常流量结构优化方案 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '方案总览'
kv_sheet(ws, f'{BRAND} · 日常流量结构优化方案（{PLAN_PERIOD}）', [
    ('任务边界', '日常平销期流量健康度诊断与结构调优；不做双11大促预算倒推，不使用大促权重。'),
    ('基线', f'{BASE_PERIOD}：{TOTALS["uv"]:,} UV、{TOTALS["orders"]:,}单、GMV {TOTALS["gmv"]:,.0f}元；转化率{TOTALS["cvr"]:.3f}%、客单价{TOTALS["aov"]:.2f}元。'),
    ('目标', f'{PLAN_PERIOD}等效盘：{TOTALS["target_uv"]:,} UV、{TOTALS["target_orders"]:,}单、GMV {TOTALS["target_gmv"]:,.0f}元；转化率{TOTALS["target_cvr"]:.3f}%、客单价{TOTALS["target_aov"]:.2f}元。'),
    ('结构目标', '搜索42.0%、推荐31.0%、内容18.0%、私域6.0%、直接及其他3.0%；总UV保持1,680,000不变。'),
    ('增量', f'GMV+{GMV_INC:,.0f}元/+{GMV_INC / TOTALS["gmv"] * 100:.2f}%；订单+{ORDER_INC:,}单/+{ORDER_INC / TOTALS["orders"] * 100:.2f}%。'),
    ('经济性', f'媒体费用节约{MEDIA_SAVING:,.0f}元；行动成本{ACTION_COST:,.0f}元；净收益{NET_BENEFIT:,.2f}元；收益成本比{BENEFIT_COST_RATIO:.2f}。'),
])
ws = wb.create_sheet('基线诊断')
diag_rows = []
for g in GROUPS:
    b = BASE_G[g]
    issue = {
        '搜索': '占比在目标带内，但品牌词UV占42.0%、场景/问题词仅19.0%，长尾承接不足。',
        '推荐': '占比38.0%超出34.0%上限，转化率1.982%，付费推荐转化率仅1.80%。',
        '内容': '占比13.0%低于15.0%下限；新客效率高但规模不足。',
        '私域': '占比和转化率健康，主要提升空间是承接客单价。',
        '直接/其他': '占比健康但转化率低，目标仅保留高质量直接访问。',
    }[g]
    diag_rows.append((g, b['uv'], pct1(b['uv'], TOTAL_UV), b['orders'], r3(b['cvr']), r2(b['aov']), b['gmv'], issue))
fill_sheet(ws, '渠道结构健康诊断', ['渠道组', 'UV', '占比%', '订单', '转化率%', '客单价', 'GMV元', '核心诊断'], diag_rows,
           [12, 12, 10, 10, 11, 10, 13, 92])
ws = wb.create_sheet('结构目标与GMV勾稽')
rows = []
for g in GROUPS:
    b, t = BASE_G[g], TARGET_G[g]
    rows.append((g, b['uv'], t['uv'], pct1(t['uv'], TOTAL_UV), b['orders'], t['orders'], b['gmv'], t['gmv'], t['gmv'] - b['gmv']))
rows.append(('合计', TOTALS['uv'], TOTALS['target_uv'], 100.0, TOTALS['orders'], TOTALS['target_orders'], TOTALS['gmv'], TOTALS['target_gmv'], GMV_INC))
fill_sheet(ws, '目标结构与GMV勾稽', ['渠道组', '基线UV', '目标UV', '目标占比%', '基线订单', '目标订单', '基线GMV', '目标GMV', 'GMV增量'], rows,
           [12, 12, 12, 11, 11, 11, 13, 13, 12])
ws = wb.create_sheet('搜索调优方案')
search_rows = [(name, uv, pct1(uv, BASE_G['搜索']['uv']), orders, tuv, pct1(tuv, TARGET_G['搜索']['uv']), torders, '品牌依赖下降/场景长尾提升' if name in ('品牌词', '场景/问题词') else '保持承接') for name, uv, orders, tuv, torders in SEARCH_TERMS]
fill_sheet(ws, '搜索词型与落地承接方案', ['词型', '基线UV', '基线占比%', '基线订单', '目标UV', '目标占比%', '目标订单', '动作方向'], search_rows,
           [18, 12, 11, 11, 12, 11, 11, 58])
ws = wb.create_sheet('推荐调优方案')
rows = [(typ, name, uv, orders, r3(orders / uv * 100), tuv, torders, r3(torders / tuv * 100)) for typ, name, uv, orders, tuv, torders in RECO_DETAIL]
fill_sheet(ws, '推荐版位与人群调优', ['类型', '版位/人群', '基线UV', '基线订单', '基线转化率%', '目标UV', '目标订单', '目标转化率%'], rows,
           [16, 20, 12, 11, 13, 12, 11, 13])
ws = wb.create_sheet('内容与私域方案')
rows = []
for name in ['短视频', '直播', '图文种草', '会员私域']:
    c = next(x for x in CHANNELS if x['name'] == name)
    rows.append((name, c['uv'], c['target_uv'], c['orders'], c['target_orders'], c['gmv'], c['target_gmv'], c['new'], c['target_new'], '放大内容供给' if c['group'] == '内容' else '承接与复购效率提升'))
fill_sheet(ws, '内容矩阵与私域承接', ['渠道', '基线UV', '目标UV', '基线订单', '目标订单', '基线GMV', '目标GMV', '基线新客订单', '目标新客订单', '定位'], rows,
           [14, 11, 11, 11, 11, 13, 13, 13, 13, 34])
ws = wb.create_sheet('资源预算与经济性')
fill_sheet(ws, '资源预算、媒体费用与净收益', ['项目', '金额/数量', '计算或说明'],
           [('增量行动成本合计', ACTION_COST, '8项动作成本加总'),
            ('媒体费用变化', TOTALS['target_media'] - TOTALS['media'], '666,960-716,520=-49,560元'),
            ('GMV增量', GMV_INC, '8,508,003-7,718,421'),
            ('贡献毛利', r2(INCREMENTAL_MARGIN), 'GMV增量×36%'),
            ('总收益', r2(TOTAL_BENEFIT), '贡献毛利+媒体费用节约'),
            ('净收益', r2(NET_BENEFIT), '总收益-行动成本'),
            ('收益成本比', round(BENEFIT_COST_RATIO, 2), '总收益/行动成本'),
            ('内容排产', '短视频48件/直播40场/图文64篇', '周产能利用率分别为85.7%/83.3%/88.9%')],
           [22, 28, 88])
ws = wb.create_sheet('八周排期与实验门禁')
fill_sheet(ws, 'W27~W34排期与阶段门禁', ['周次', '日期', '阶段重点', '关键动作', '阶段门禁'], plan_rows, [9, 24, 20, 78, 52])
ws = wb.create_sheet('监控指标与风险回退')
fill_sheet(ws, '九项KPI与风险回退', ['KPI/触发', '目标或动作', '频率/责任', '说明'],
           [(x[0], x[2], x[3], x[4]) for x in kpi_rows] + [(x[0], x[1], x[2], '风险回退') for x in risk_rows],
           [38, 70, 20, 66])
save(wb, DEL, '棉朵BloomBaby日常流量结构优化方案.xlsx')
# ============ stats.json ============
stats = OrderedDict([
    ('brand', BRAND), ('decision_date', DECISION_DATE), ('base_period', BASE_PERIOD), ('plan_period', PLAN_PERIOD),
    ('baseline', OrderedDict([
        ('uv', TOTALS['uv']), ('orders', TOTALS['orders']), ('gmv_yuan', r2(TOTALS['gmv'])),
        ('cvr_pct', r3(TOTALS['cvr'])), ('aov_yuan', r2(TOTALS['aov'])), ('media_cost_yuan', r2(TOTALS['media'])),
        ('new_orders', TOTALS['new']), ('new_order_share_pct', r2(TOTALS['new'] / TOTALS['orders'] * 100)),
    ])),
    ('weekly_seasonality', OrderedDict([('uv', week_uv), ('uv_index_min', r2(min(week_uv) / WEEK_UV_MEAN * 100)), ('uv_index_max', r2(max(week_uv) / WEEK_UV_MEAN * 100)), ('uv_cv_pct', r2(WEEK_UV_CV))])),
    ('target', OrderedDict([
        ('uv', TOTALS['target_uv']), ('orders', TOTALS['target_orders']), ('gmv_yuan', r2(TOTALS['target_gmv'])),
        ('cvr_pct', r3(TOTALS['target_cvr'])), ('aov_yuan', r2(TOTALS['target_aov'])), ('media_cost_yuan', r2(TOTALS['target_media'])),
        ('new_orders', TOTALS['target_new']), ('new_order_share_pct', r2(TOTALS['target_new'] / TOTALS['target_orders'] * 100)),
    ])),
    ('groups', OrderedDict((g, OrderedDict([
        ('baseline', BASE_G[g]), ('target', TARGET_G[g]),
        ('baseline_share_pct', pct1(BASE_G[g]['uv'], TOTAL_UV)), ('target_share_pct', pct1(TARGET_G[g]['uv'], TOTAL_UV)),
    ])) for g in GROUPS)),
    ('diagnostics', OrderedDict([
        ('paid_uv_base', PAID_UV_BASE), ('paid_uv_target', PAID_UV_TARGET),
        ('paid_dependency_base_pct', r2(PAID_DEP_BASE)), ('paid_dependency_target_pct', r2(PAID_DEP_TARGET)),
        ('detail_reach_base_pct', r2(FUNNEL['detail_base'])), ('detail_reach_target_pct', r2(FUNNEL['detail_target'])),
        ('cart_base_pct', r3(FUNNEL['cart_base'])), ('cart_target_pct', r3(FUNNEL['cart_target'])),
        ('bounce_base_pct', r2(FUNNEL['bounce_base'])), ('bounce_target_pct', r2(FUNNEL['bounce_target'])),
        ('content_new_orders_base', CONTENT_NEW_BASE), ('content_new_orders_target', CONTENT_NEW_TARGET),
        ('content_new_contribution_base_pct', r2(CONTENT_NEW_CONTRIB_BASE)),
        ('content_new_contribution_target_pct', r2(CONTENT_NEW_CONTRIB_TARGET)),
    ])),
    ('search_terms', OrderedDict((x[0], OrderedDict([('base_uv', x[1]), ('base_orders', x[2]), ('target_uv', x[3]), ('target_orders', x[4])])) for x in SEARCH_TERMS)),
    ('increment', OrderedDict([
        ('orders', ORDER_INC), ('orders_pct', r2(ORDER_INC / TOTALS['orders'] * 100)),
        ('gmv_yuan', GMV_INC), ('gmv_pct', r2(GMV_INC / TOTALS['gmv'] * 100)),
        ('mix_only_gmv_yuan_exact', r2(MIX_GMV_EXACT)), ('mix_only_gmv_yuan_rounded', round(MIX_GMV_EXACT)),
        ('structure_contribution_yuan', STRUCTURE_CONTRIB), ('efficiency_aov_contribution_yuan', EFFICIENCY_CONTRIB),
        ('structure_share_of_increment_pct', r2(STRUCTURE_CONTRIB / GMV_INC * 100)),
        ('efficiency_share_of_increment_pct', r2(EFFICIENCY_CONTRIB / GMV_INC * 100)),
    ])),
    ('economics', OrderedDict([
        ('media_saving_yuan', MEDIA_SAVING), ('action_cost_yuan', ACTION_COST),
        ('contribution_margin_rate', CONTRIBUTION_MARGIN_RATE), ('incremental_margin_yuan', r2(INCREMENTAL_MARGIN)),
        ('total_benefit_yuan', r2(TOTAL_BENEFIT)), ('net_benefit_yuan', r2(NET_BENEFIT)),
        ('benefit_cost_ratio', round(BENEFIT_COST_RATIO, 2)), ('media_roi_base', r2(MEDIA_ROI_BASE)),
        ('media_roi_target', r2(MEDIA_ROI_TARGET)), ('media_roi_uplift_pct', r2((MEDIA_ROI_TARGET / MEDIA_ROI_BASE - 1) * 100)),
    ])),
    ('media_migration', OrderedDict((c['name'], OrderedDict([('base', c['media']), ('target', c['target_media']), ('delta', c['target_media'] - c['media'])])) for c in CHANNELS if c['media'] or c['target_media'])),
    ('content_production', OrderedDict((x[0], OrderedDict([('base_qty', x[1]), ('target_qty', x[2]), ('unit_cost', x[3]), ('weekly_capacity', x[4]), ('target_total_cost', x[2] * x[3]), ('incremental_cost', (x[2] - x[1]) * x[3])])) for x in CONTENT_PROD)),
    ('identity', '1680000=655200+638400+218400+100800+67200; 8508003=4434488+1478180+1583961+837144+174230; 61267=32356+11474+10583+5544+1310'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done;', stats['identity'])
