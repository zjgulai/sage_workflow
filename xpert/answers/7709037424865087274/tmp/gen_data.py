#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037424865087274 分析店铺页面转化（P2 meta_hit=false）
# 场景：棉朵BloomBaby官方商城首页→商详页转化漏斗（曝光→点击→加购→下单→支付）
#       +首页热区归因；V1旧版(09-01~14)/V2新版(09-15~30)版本对比。
# 数据模型=版本(2)×设备(3)×来源(4)=24个单元格漏斗底账+10个热区×2版本归因底账，
# 全部聚合由单元格整数求和得出，数字机械重算。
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
PERIOD = '2026-09-01~09-30'
REPORT_DATE = '2026-10-15'

# ============ 版本维度：V1旧版 / V2新版 ============
VERSIONS = [
    ('V1', 'V1旧版首页', '2026-09-01~09-14', 14, 868000),
    ('V2', 'V2新版首页', '2026-09-15~09-30', 16, 992000),
]

# ============ 设备维度（移动端优先） ============
DEVICES = [
    ('app', '官方App'),
    ('mini', '微信小程序'),
    ('pc', 'PC网页'),
]
DEVICE_SHARE = {'app': 0.62, 'mini': 0.28, 'pc': 0.10}

# ============ 流量来源维度 ============
SOURCES = [
    ('organic', '自然搜索/直接访问'),
    ('paid', '付费投放（信息流/搜索广告）'),
    ('member', '会员召回/App推送'),
    ('store', '门店扫码/线下引流'),
]
SOURCE_SHARE = {'organic': 0.38, 'paid': 0.26, 'member': 0.18, 'store': 0.18}

# ============ 漏斗参数 ============
# F0首页曝光人次→F1商详进入会话→F2加购会话→F3下单会话→F4支付成功会话；会话级首次触点归因，严格嵌套。
STAGE_NAMES = ['F0首页曝光', 'F1商详进入', 'F2加购', 'F3下单', 'F4支付']
BASE_RATE = (0.195, 0.385, 0.585, 0.795)  # V1基准逐级转化率
VERSION_MULT = {'V1': (1.00, 1.00, 1.00, 1.00), 'V2': (1.10, 1.05, 1.02, 1.01)}
DEVICE_MULT = {
    'app': (1.00, 1.00, 1.00, 1.00),
    'mini': (0.95, 1.02, 1.00, 0.99),
    'pc': (1.10, 0.90, 0.86, 0.88),
}
SOURCE_MULT = {
    'organic': (1.00, 1.00, 1.00, 1.00),
    'paid': (1.18, 0.90, 0.86, 0.90),
    'member': (1.05, 1.12, 1.10, 1.08),
    'store': (0.90, 1.15, 1.12, 1.10),
}

# ============ 周度窗口（09月4个窗口，归属版本按日期） ============
WINDOWS = [
    ('W1', '09-01~07', 7, 'V1', (1.00, 1.00, 1.00, 1.00)),
    ('W2', '09-08~14', 7, 'V1', (1.02, 0.97, 0.97, 0.97)),
    ('W3', '09-15~21', 7, 'V2', (1.00, 1.00, 1.00, 1.00)),
    ('W4', '09-22~30', 9, 'V2', (1.03, 0.95, 0.95, 0.96)),
]

# ============ 首页热区（10个，版本×热区底账） ============
# (id, 名称, 类型, 位置说明, V1曝光率, V2曝光率, V1 CTR, V2 CTR, 目标CTR, 备注)
ZONES = [
    ('Z01', '首屏大促Banner轮播', '营销Banner', '首屏顶部', 0.95, 0.96, 0.048, 0.055, 0.050, 'V2换新素材与优惠券角标'),
    ('Z02', '金刚区品类快捷入口', '品类导航', '首屏下方6宫格', 0.88, 0.90, 0.062, 0.058, 0.060, 'V2由5宫格扩为6宫格新增玩具入口'),
    ('Z03', '限时秒杀楼层', '营销楼层', 'V1第5屏/V2第3屏', 0.42, 0.68, 0.075, 0.082, 0.080, 'V2楼层前移，曝光率大幅提升'),
    ('Z04', '新品首发楼层', '商品楼层', '中屏', 0.55, 0.55, 0.052, 0.050, 0.050, '双版本结构一致'),
    ('Z05', '纸尿裤销量榜楼层', '商品楼层', '中屏', 0.60, 0.60, 0.058, 0.056, 0.055, '核心品类楼层'),
    ('Z06', '奶粉营养楼层', '商品楼层', '中屏', 0.58, 0.58, 0.050, 0.049, 0.050, '核心品类楼层'),
    ('Z07', '辅食喂养楼层', '商品楼层', '下屏', 0.50, 0.50, 0.046, 0.045, 0.045, '折叠线以下'),
    ('Z08', '洗护服饰楼层', '商品楼层', '下屏', 0.48, 0.48, 0.044, 0.043, 0.045, '折叠线以下'),
    ('Z09', '会员日权益楼层', '权益楼层', '下屏', 0.45, 0.45, 0.040, 0.038, 0.040, 'V2权益文案改版'),
    ('Z10', '搜索框与热词推荐', '搜索入口', '顶部常驻', 0.70, 0.72, 0.085, 0.080, 0.080, '高意向入口'),
]
# 首次点击主归因会话占比（F1会话按首个点击热区归属，各版本合计=1）
PRIMARY_SHARE = {
    'V1': {'Z01': 0.14, 'Z02': 0.20, 'Z03': 0.09, 'Z04': 0.06, 'Z05': 0.11,
           'Z06': 0.08, 'Z07': 0.04, 'Z08': 0.03, 'Z09': 0.01, 'Z10': 0.24},
    'V2': {'Z01': 0.15, 'Z02': 0.17, 'Z03': 0.15, 'Z04': 0.05, 'Z05': 0.10,
           'Z06': 0.08, 'Z07': 0.04, 'Z08': 0.03, 'Z09': 0.01, 'Z10': 0.22},
}

# ============ 商品品类结构（加购/支付分布与AOV） ============
CATEGORIES = [
    ('纸尿裤', 159, 0.24, 0.27),
    ('婴幼儿奶粉', 268, 0.18, 0.20),
    ('辅食营养', 89, 0.16, 0.15),
    ('洗护用品', 76, 0.14, 0.14),
    ('玩具童车', 329, 0.12, 0.09),
    ('服饰寝具', 118, 0.16, 0.15),
]

# ============ 环节归因（流失人数+归因样本+原因分布） ============
# (转化, 流失描述, 原因列表[(原因,占比)])；流失人数/样本数在计算后填充
TRANSITIONS = [
    ('T0→F1', '首页曝光未进入商详',
     [('找不到目标商品/搜索路径不清晰', 0.24), ('首屏信息过载/楼层过多', 0.18),
      ('价格预期不符', 0.15), ('内容陈旧/活动不吸引', 0.13),
      ('加载慢/跳出', 0.11), ('有明确目标走搜索或直达', 0.10), ('其他', 0.09)]),
    ('T1→F2', '进入商详未加购',
     [('价格顾虑', 0.22), ('评价口碑不足', 0.18), ('规格参数不确定', 0.16),
      ('对比竞品中', 0.14), ('运费/物流时效疑虑', 0.12), ('促销力度不够', 0.10), ('其他', 0.08)]),
    ('T2→F3', '加购未下单',
     [('优惠券/凑单犹豫', 0.26), ('库存不足/缺货', 0.18), ('临时加购忘记结算', 0.16),
      ('比价流失', 0.14), ('结算流程繁琐', 0.12), ('支付方式顾虑', 0.08), ('其他', 0.06)]),
    ('T3→F4', '下单未支付',
     [('支付失败/网络异常', 0.28), ('改主意/比价', 0.22), ('物流时效不满', 0.16),
      ('优惠券过期/失效', 0.12), ('重复下单取消', 0.10), ('收货/售后顾虑', 0.07), ('其他', 0.05)]),
]
ATTRIB_SAMPLE = {'T0→F1': 3200, 'T1→F2': 2600, 'T2→F3': 2100, 'T3→F4': 1600}


def iround(x):
    return int(x + 0.5)


def clip(x, lo=0.005, hi=0.99):
    return min(max(x, lo), hi)


def rate(a, b):
    """a/b 百分比，保留1位小数；b=0返回0.0"""
    return round(a / b * 100, 1) if b else 0.0


def largest_remainder(weights, total):
    """weights: dict key->float；返回 dict key->int，合计恰为 total"""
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


# ============ 三维漏斗底账：版本 × 设备 × 来源 ============
CELLS = []
for vk, vname, vperiod, vdays, vf0 in VERSIONS:
    w = {}
    for dk, _ in DEVICES:
        for sk, _ in SOURCES:
            w[(dk, sk)] = DEVICE_SHARE[dk] * SOURCE_SHARE[sk]
    f0_cells = largest_remainder(w, vf0)
    for dk, dname in DEVICES:
        for sk, sname in SOURCES:
            f0 = f0_cells[(dk, sk)]
            rates = []
            for i in range(4):
                rates.append(clip(BASE_RATE[i] * VERSION_MULT[vk][i]
                                  * DEVICE_MULT[dk][i] * SOURCE_MULT[sk][i]))
            f1 = iround(f0 * rates[0])
            f2 = iround(f1 * rates[1])
            f3 = iround(f2 * rates[2])
            f4 = iround(f3 * rates[3])
            CELLS.append(OrderedDict([
                ('version', vk), ('version_name', vname), ('dev', dk), ('dev_name', dname),
                ('src', sk), ('src_name', sname), ('f0', f0), ('f1', f1), ('f2', f2),
                ('f3', f3), ('f4', f4),
                ('r1', rate(f1, f0)), ('r2', rate(f2, f1)), ('r3', rate(f3, f2)), ('r4', rate(f4, f3)),
            ]))


def agg(cells):
    keys = ['f0', 'f1', 'f2', 'f3', 'f4']
    return {k: sum(x[k] for x in cells) for k in keys}


def by(pred):
    return [x for x in CELLS if pred(x)]


VER_AGG = OrderedDict((vk, agg(by(lambda x, vk=vk: x['version'] == vk))) for vk, *_ in VERSIONS)
DEV_AGG = OrderedDict((dk, agg(by(lambda x, dk=dk: x['dev'] == dk))) for dk, _ in DEVICES)
SRC_AGG = OrderedDict((sk, agg(by(lambda x, sk=sk: x['src'] == sk))) for sk, _ in SOURCES)
TOTAL = agg(CELLS)


def funnel_rates(a):
    return (rate(a['f1'], a['f0']), rate(a['f2'], a['f1']),
            rate(a['f3'], a['f2']), rate(a['f4'], a['f3']),
            rate(a['f4'], a['f0']))


# ============ 机械勾稽断言 ============
for vk, vname, vperiod, vdays, vf0 in VERSIONS:
    assert VER_AGG[vk]['f0'] == vf0, f'{vk} f0 mismatch'
assert TOTAL['f0'] == 1860000
for a in [VER_AGG['V1'], VER_AGG['V2'], TOTAL] + list(DEV_AGG.values()) + list(SRC_AGG.values()):
    assert a['f4'] <= a['f3'] <= a['f2'] <= a['f1'] <= a['f0']
for x in CELLS:
    assert x['f4'] <= x['f3'] <= x['f2'] <= x['f1'] <= x['f0']
assert sum(PRIMARY_SHARE['V1'].values()) == 1.0 and sum(PRIMARY_SHARE['V2'].values()) == 1.0
assert sum(c[2] for c in CATEGORIES) == 1.0 and sum(c[3] for c in CATEGORIES) == 1.0
for t, desc, reasons in TRANSITIONS:
    assert abs(sum(sh for _, sh in reasons) - 1.0) < 1e-9, t

# ============ 周度窗口漏斗（窗口口径：版本汇总率×窗口质量系数） ============
VER_RATE = {vk: funnel_rates(VER_AGG[vk])[:4] for vk, *_ in VERSIONS}
WINDOW_ROWS = []
for wid, wlabel, wdays, wv, wmult in WINDOWS:
    vk = next(v[0] for v in VERSIONS if v[0] == wv)
    vf0 = next(v[4] for v in VERSIONS if v[0] == wv)
    vdays = next(v[3] for v in VERSIONS if v[0] == wv)
    f0 = round(vf0 * wdays / vdays)
    rates = [clip(VER_RATE[wv][i] / 100 * wmult[i]) for i in range(4)]
    f1 = iround(f0 * rates[0])
    f2 = iround(f1 * rates[1])
    f3 = iround(f2 * rates[2])
    f4 = iround(f3 * rates[3])
    WINDOW_ROWS.append(OrderedDict([
        ('wid', wid), ('label', wlabel), ('days', wdays), ('version', wv), ('f0', f0),
        ('f1', f1), ('f2', f2), ('f3', f3), ('f4', f4),
        ('r1', rate(f1, f0)), ('r2', rate(f2, f1)), ('r3', rate(f3, f2)),
        ('r4', rate(f4, f3)), ('rcum', rate(f4, f0)),
    ]))
assert sum(w['f0'] for w in WINDOW_ROWS if w['version'] == 'V1') == VER_AGG['V1']['f0']
assert sum(w['f0'] for w in WINDOW_ROWS if w['version'] == 'V2') == VER_AGG['V2']['f0']

# ============ 热区底账 ============
PRIMARY_ALLOC = {vk: largest_remainder(PRIMARY_SHARE[vk], VER_AGG[vk]['f1']) for vk in ('V1', 'V2')}
ZONE_ROWS = []
for zid, zname, ztype, zpos, e1, e2, c1, c2, target, note in ZONES:
    for vk, vf0 in (('V1', VER_AGG['V1']['f0']), ('V2', VER_AGG['V2']['f0'])):
        exp_rate = e1 if vk == 'V1' else e2
        ctr = c1 if vk == 'V1' else c2
        exposure = iround(vf0 * exp_rate)
        clicks = iround(exposure * ctr)
        primary = PRIMARY_ALLOC[vk][zid]
        ZONE_ROWS.append(OrderedDict([
            ('version', vk), ('zone', zid), ('name', zname), ('type', ztype), ('pos', zpos),
            ('exposure', exposure), ('clicks', clicks), ('ctr', round(ctr * 100, 1)),
            ('target', round(target * 100, 1)), ('primary', primary),
            ('primary_share', round(PRIMARY_SHARE[vk][zid] * 100, 1)), ('note', note),
        ]))
for vk in ('V1', 'V2'):
    rows = [z for z in ZONE_ROWS if z['version'] == vk]
    assert sum(z['primary'] for z in rows) == VER_AGG[vk]['f1'], f'{vk} primary mismatch'

# ============ 品类结构 ============
CAT_ROWS = []
ADD_ALLOC = largest_remainder({c[0]: c[2] for c in CATEGORIES}, TOTAL['f2'])
PAY_ALLOC = largest_remainder({c[0]: c[3] for c in CATEGORIES}, TOTAL['f4'])
for cname, aov, ashare, pshare in CATEGORIES:
    add_sessions = ADD_ALLOC[cname]
    pay_sessions = PAY_ALLOC[cname]
    gmv = pay_sessions * aov
    CAT_ROWS.append(OrderedDict([
        ('name', cname), ('aov', aov), ('add_share', ashare), ('pay_share', pshare),
        ('add_sessions', add_sessions), ('pay_sessions', pay_sessions), ('gmv', gmv),
        ('eff_index', round(pshare / ashare, 3)),
    ]))
assert sum(c['add_sessions'] for c in CAT_ROWS) == TOTAL['f2']
assert sum(c['pay_sessions'] for c in CAT_ROWS) == TOTAL['f4']
TOTAL_GMV = sum(c['gmv'] for c in CAT_ROWS)

# ============ 环节归因 ============
STAGE_DROPS = [TOTAL['f0'] - TOTAL['f1'], TOTAL['f1'] - TOTAL['f2'],
               TOTAL['f2'] - TOTAL['f3'], TOTAL['f3'] - TOTAL['f4']]
TRANSITION_ROWS = []
for (tname, desc, reasons), drop in zip(TRANSITIONS, STAGE_DROPS):
    nsamp = ATTRIB_SAMPLE[tname]
    counts = [iround(nsamp * sh) for _, sh in reasons]
    counts[-1] += nsamp - sum(counts)
    TRANSITION_ROWS.append(OrderedDict([
        ('t', tname), ('desc', desc), ('drop', drop), ('sample', nsamp),
        ('coverage', rate(nsamp, drop)),
        ('reasons', [(n, c, rate(c, nsamp)) for (n, _), c in zip(reasons, counts)]),
    ]))

# ============ KPI 评估 ============
KPI_DEF = [
    ('KPI-01 首页→商详点击率', 'F1/F0', 20.0, 18.0, 15.0),
    ('KPI-02 商详加购率', 'F2/F1', 38.0, 35.0, 30.0),
    ('KPI-03 下单率', 'F3/F2', 56.0, 52.0, 46.0),
    ('KPI-04 支付率', 'F4/F3', 77.0, 73.0, 68.0),
    ('KPI-05 累计转化率', 'F4/F0', 3.4, 3.0, 2.5),
]


def light(v, base, warn, red):
    if v < red:
        return '红灯'
    if v < warn:
        return '黄灯'
    if v < base:
        return '关注'
    return '绿灯'


def stage_rates_for(a):
    return {'r1': rate(a['f1'], a['f0']), 'r2': rate(a['f2'], a['f1']),
            'r3': rate(a['f3'], a['f2']), 'r4': rate(a['f4'], a['f3']),
            'rcum': rate(a['f4'], a['f0'])}


KPI_KEY = {'KPI-01': 'r1', 'KPI-02': 'r2', 'KPI-03': 'r3', 'KPI-04': 'r4', 'KPI-05': 'rcum'}
KPI_ROWS = []
for name, formula, base, warn, red in KPI_DEF:
    kpi_key = name.split(' ')[0]
    for vk, vname, *_ in VERSIONS:
        v = stage_rates_for(VER_AGG[vk])[KPI_KEY[kpi_key]]
        KPI_ROWS.append((name, formula, vname, v, base, warn, red, light(v, base, warn, red)))
    v = stage_rates_for(TOTAL)[KPI_KEY[kpi_key]]
    KPI_ROWS.append((name, formula, '合计', v, base, warn, red, light(v, base, warn, red)))

# ============ 附件01 首页模块与热区底账 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '首页模块清单'
fill_sheet(ws, f'{BRAND} · 附件01 首页模块清单与转化目标（{PERIOD}，移动端优先）',
           ['模块/热区', '类型', '位置', '曝光口径', '转化目标', '移动端约束', 'V1→V2变更'],
           [(z[1], z[2], z[3], '会话内曝光人次（去重）',
             f'点击率目标{z[8]:.0%}（→商详）',
             '375px基准宽度；首屏3秒内可见；触控热区≥44px',
             z[9]) for z in ZONES],
           [22, 10, 18, 22, 18, 44, 44])
ws = wb.create_sheet('热区点击明细')
rows = []
for z in ZONE_ROWS:
    rows.append((z['version'], z['zone'], z['name'], z['type'], z['exposure'], z['clicks'],
                 z['ctr'], f"{z['target']:.1f}", z['primary'], f"{z['primary_share']:.1f}%", z['note']))
fill_sheet(ws, '热区曝光/点击/首次归因明细（点击人次=会话内每热区去重，会话可点多热区故合计≥F1）',
           ['版本', '热区', '名称', '类型', '曝光人次', '点击人次', 'CTR%', '目标CTR%',
            '首次归因会话', '归因占比%', '备注'], rows,
           [8, 8, 20, 10, 12, 12, 8, 10, 14, 10, 44])
ws = wb.create_sheet('热区归因规则')
kv_sheet(ws, '热区归因口径与规则', [
    ('曝光口径', '热区曝光人次=会话内该热区至少一次可见（IntersectionObserver≥50%面积、≥1秒）；首屏外楼层按实际滚动曝光计，不按F0全量计。'),
    ('点击口径', '热区点击人次=会话内该热区进入商详的去重人次；同一会话点击多个热区分别计数，故Σ热区点击≥F1商详进入会话。'),
    ('首次归因', 'F1商详进入会话按会话内首个首页→商详点击热区归属，10个热区首次归因会话之和=F1，构成完整分割。'),
    ('CTR判定', '热区CTR=点击人次/曝光人次；目标CTR按热区类型设定（搜索/品类导航高于营销楼层）。'),
    ('跨版本比较', 'V1与V2为不同时期对照（09-01~14 vs 09-15~30），大促预热流量结构变化需在结论中标注，不能等同A/B实验因果。'),
])
save(wb, ATT, '附件01_首页模块与热区底账.xlsx')

# ============ 附件02 漏斗分层底账 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '漏斗口径定义'
fill_sheet(ws, '首页→商详转化漏斗口径（会话级首次触点归因，严格嵌套 F_{i+1}⊆F_i）',
           ['环节', '定义', '计量单位', '分母', '口径说明'],
           [('F0 首页曝光', '会话内首页至少一次可见≥1秒（含前后台切换回首页）', '会话人次', '—', '按设备×来源×版本归集；机器人与内部流量已过滤'),
            ('F1 商详进入', '会话内经首页热区至少一次点击进入商品详情页', '会话人次', 'F0', '仅计首页归因入口；会话内多次点击去重；搜索直达/收藏夹进入不计入本漏斗'),
            ('F2 加购', 'F1会话内至少一次点击“加入购物车”且成功', '会话人次', 'F1', '加购失败（库存锁定失败/登录拦截）不计'),
            ('F3 下单', 'F2会话内至少一次提交订单（含未支付）', '会话人次', 'F2', '提交后取消仍计入F3，取消在归因调研中单列'),
            ('F4 支付', 'F3会话内至少一笔订单支付成功', '会话人次', 'F3', '支付超时/失败不计；同一会话多笔订单去重'),
            ('窗口', '同一会话内行为计入；会话超时30分钟无操作结束，不跨天延续', '—', '—', '归因窗口=会话级，非用户级T+N窗口')],
           [12, 56, 12, 10, 72])
ws = wb.create_sheet('版本漏斗总账')
rows = []
for vk, vname, vperiod, vdays, vf0 in VERSIONS:
    a = VER_AGG[vk]
    sr = funnel_rates(a)
    rows.append((vname, vperiod, vdays, a['f0'], a['f1'], rate(a['f1'], a['f0']),
                 a['f2'], sr[1], a['f3'], sr[2], a['f4'], sr[3], sr[4]))
a = TOTAL
sr = funnel_rates(a)
rows.append(('合计', PERIOD, 30, a['f0'], a['f1'], rate(a['f1'], a['f0']),
             a['f2'], sr[1], a['f3'], sr[2], a['f4'], sr[3], sr[4]))
fill_sheet(ws, '版本漏斗总账（会话人次；转化率%）',
           ['版本', '周期', '天数', 'F0曝光', 'F1商详', '点击率%', 'F2加购', '加购率%',
            'F3下单', '下单率%', 'F4支付', '支付率%', '累计转化率%'], rows,
           [14, 20, 8, 11, 11, 9, 10, 9, 10, 9, 10, 9, 12])
ws = wb.create_sheet('设备维度漏斗')
rows = []
for dk, dname in DEVICES:
    a = DEV_AGG[dk]
    sr = funnel_rates(a)
    rows.append((dname, a['f0'], rate(a['f0'], TOTAL['f0']), a['f1'], rate(a['f1'], a['f0']),
                 a['f2'], sr[1], a['f3'], sr[2], a['f4'], sr[3], sr[4]))
rows.append(('合计', TOTAL['f0'], 100.0, TOTAL['f1'], rate(TOTAL['f1'], TOTAL['f0']),
             TOTAL['f2'], funnel_rates(TOTAL)[1], TOTAL['f3'], funnel_rates(TOTAL)[2],
             TOTAL['f4'], funnel_rates(TOTAL)[3], funnel_rates(TOTAL)[4]))
fill_sheet(ws, '设备维度漏斗汇总（版本×来源合并，转化率%）',
           ['设备', 'F0曝光', '曝光占比%', 'F1商详', '点击率%', 'F2加购', '加购率%',
            'F3下单', '下单率%', 'F4支付', '支付率%', '累计转化率%'], rows,
           [12, 11, 10, 11, 9, 10, 9, 10, 9, 10, 9, 12])
ws = wb.create_sheet('来源维度漏斗')
rows = []
for sk, sname in SOURCES:
    a = SRC_AGG[sk]
    sr = funnel_rates(a)
    rows.append((sname, a['f0'], rate(a['f0'], TOTAL['f0']), a['f1'], rate(a['f1'], a['f0']),
                 a['f2'], sr[1], a['f3'], sr[2], a['f4'], sr[3], sr[4]))
rows.append(('合计', TOTAL['f0'], 100.0, TOTAL['f1'], rate(TOTAL['f1'], TOTAL['f0']),
             TOTAL['f2'], funnel_rates(TOTAL)[1], TOTAL['f3'], funnel_rates(TOTAL)[2],
             TOTAL['f4'], funnel_rates(TOTAL)[3], funnel_rates(TOTAL)[4]))
fill_sheet(ws, '流量来源维度漏斗汇总（版本×设备合并，转化率%）',
           ['来源', 'F0曝光', '曝光占比%', 'F1商详', '点击率%', 'F2加购', '加购率%',
            'F3下单', '下单率%', 'F4支付', '支付率%', '累计转化率%'], rows,
           [26, 11, 10, 11, 9, 10, 9, 10, 9, 10, 9, 12])
ws = wb.create_sheet('三维交叉明细')
rows = []
for x in CELLS:
    rows.append((x['version_name'], x['dev_name'], x['src_name'], x['f0'], x['f1'],
                 x['r1'], x['f2'], x['r2'], x['f3'], x['r3'], x['f4'], x['r4'],
                 rate(x['f4'], x['f0'])))
fill_sheet(ws, '版本×设备×来源三维交叉明细（24行=2版本×3设备×4来源）',
           ['版本', '设备', '来源', 'F0曝光', 'F1商详', '点击率%', 'F2加购', '加购率%',
            'F3下单', '下单率%', 'F4支付', '支付率%', '累计转化率%'], rows,
           [12, 12, 24, 10, 10, 9, 10, 9, 10, 9, 10, 9, 12])
ws = wb.create_sheet('周度趋势')
rows = [(w['wid'], w['label'], w['version'], w['days'], w['f0'], w['f1'], w['r1'],
         w['f2'], w['r2'], w['f3'], w['r3'], w['f4'], w['r4'], w['rcum']) for w in WINDOW_ROWS]
fill_sheet(ws, '周度窗口漏斗趋势（窗口口径=版本汇总率×窗口质量系数，与三维底账汇总口径存在±0.5pp内差异）',
           ['窗口', '日期', '版本', '天数', 'F0曝光', 'F1商详', '点击率%', 'F2加购', '加购率%',
            'F3下单', '下单率%', 'F4支付', '支付率%', '累计转化率%'], rows,
           [8, 12, 8, 7, 10, 10, 9, 10, 9, 10, 9, 10, 9, 12])
save(wb, ATT, '附件02_漏斗分层底账.xlsx')

# ============ 附件03 商品品类与流量结构 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '品类结构与AOV'
rows = [(c['name'], c['aov'], f"{c['add_share'] * 100:.0f}%", f"{c['pay_share'] * 100:.0f}%",
         c['add_sessions'], c['pay_sessions'], c['gmv'], c['eff_index']) for c in CAT_ROWS]
rows.append(('合计', '', '100%', '100%', TOTAL['f2'], TOTAL['f4'], TOTAL_GMV, ''))
fill_sheet(ws, '商品品类结构、AOV与GMV贡献（估算口径）',
           ['品类', '客单价AOV(元)', '加购会话占比', '支付会话占比', '加购会话数', '支付会话数',
            '估算GMV(元)', '转化效率指数'], rows,
           [12, 16, 14, 14, 13, 13, 16, 14])
ws = wb.create_sheet('品类口径说明')
kv_sheet(ws, '品类维度口径与边界', [
    ('加购口径', 'F2加购会话按“主加购品类”（会话内加购件数最多/金额最高者）归属，6品类占比合计=100%。'),
    ('支付口径', 'F4支付会话按“支付主商品品类”归属；会话内跨品类多单按支付金额最高品类归属。'),
    ('转化效率指数', '支付占比/加购占比；>1表示该品类加购后支付效率高于平均，<1表示偏低。纸尿裤/奶粉为刚需复购品类，玩具童车决策链长、加购后流失高。'),
    ('估算GMV', f'估算GMV=Σ(支付会话数×AOV)=支付会话{TOTAL["f4"]:,}人次加权约{TOTAL_GMV / 10000:.1f}万元/月；AOV为2026-08实付均值，不含运费与优惠券抵扣差异，仅作量级参考。'),
    ('边界', '品类归属存在±3%归因误差（跨品类凑单会话）；不作为财务GMV结论。'),
])
ws = wb.create_sheet('流量来源结构')
rows = []
for sk, sname in SOURCES:
    a = SRC_AGG[sk]
    sr = funnel_rates(a)
    rows.append((sname, f"{SOURCE_SHARE[sk] * 100:.0f}%", a['f0'], rate(a['f1'], a['f0']),
                 sr[1], sr[2], sr[3], sr[4]))
fill_sheet(ws, '流量来源结构与质量分层（结构占比为设计值，实际F0由底账求和）',
           ['来源', '设计占比', 'F0曝光', '点击率%', '加购率%', '下单率%', '支付率%', '累计转化率%'], rows,
           [26, 12, 11, 9, 9, 9, 9, 12])
ws = wb.create_sheet('版本变更影响参数')
fill_sheet(ws, 'V1→V2版本变更与预期影响（分析背景参数）',
           ['变更项', 'V1旧版', 'V2新版', '预期影响方向'],
           [('楼层结构', '秒杀楼层第5屏、9楼层', '秒杀楼层前移第3屏、金刚区扩6宫格', 'Z03曝光率0.42→0.68，点击贡献上升'),
            ('Banner素材', '常规大促素材', '新素材+券角标', 'Z01 CTR 4.8%→5.5%'),
            ('商品卡', '基础信息', '价格+券标+销量标签密度提升', '商详进入后加购率提升'),
            ('首屏性能', 'LCP约2.9s', 'LCP约1.8s（-38%）', '跳出下降、曝光有效率提升'),
            ('权益楼层', '常规权益', '会员日权益改版', 'Z09点击持平略降'),
            ('PC端', '与移动同构', '同步改版但优先级低', 'PC端转化率仍显著低于移动端')],
           [14, 40, 44, 66])
save(wb, ATT, '附件03_商品品类与流量结构.xlsx')

# ============ 附件04 页面版本与上线规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '版本上线与回滚'
fill_sheet(ws, '首页版本V1→V2上线与回滚规则（分析背景）',
           ['事项', '规则', '本期执行情况'],
           [('上线方式', 'V2新版首页2026-09-15 00:00全量切换；切换前完成移动端真机回归与PC端兼容验证', 'V1数据窗口09-01~14，V2数据窗口09-15~30'),
            ('灰度策略', '常规大促版本采用10%→50%→100%三段灰度；本次为常规迭代全量上线，未设实验分流', '无A/B分流，V1/V2为不同时期对照'),
            ('回滚触发', '首屏白屏/支付链路异常/关键楼层点击率环比下降>20%任一触发，15分钟内回滚V1', '本期未触发回滚'),
            ('数据归属', '切换时点前会话归V1、后归V2；切换日00:00整点切分', '09-15 00:00切分，归属无重叠'),
            ('移动端优先', '首页改版以375px移动端为基准设计，PC端同步但转化优化优先级低', 'PC端F0占比约10%，单独监控'),
            ('实验局限', 'V1/V2为不同时期对照而非随机A/B，流量结构与大促节奏差异需在结论中声明', '结论中已标注非因果口径')],
           [14, 78, 50])
ws = wb.create_sheet('楼层排期与预算')
fill_sheet(ws, '首页楼层排期与曝光预算（模块治理口径）',
           ['顺序', '楼层', '类型', '位置', '曝光目标CTR', '转化目标', '治理说明'],
           [(i + 1, z[1], z[2], z[3], f'{z[8]:.1%}',
             '进入商详会话贡献',
             '首屏区=Z01/Z02/Z10；核心品类区=Z05/Z06；营销区=Z03/Z09；长尾区=Z04/Z07/Z08')
            for i, z in enumerate(ZONES)],
           [8, 22, 10, 18, 14, 20, 66])
ws = wb.create_sheet('监控指标基线')
fill_sheet(ws, '首页转化监控基线（上线前30天基线）',
           ['指标', '基线值', '口径'],
           [('首页日均曝光会话', '约62,000会话/日', 'F0口径，剔除机器人与内部流量'),
            ('首页→商详点击率', '19.5%', '会话级首次触点归因'),
            ('商详加购率', '38.5%', 'F2/F1'),
            ('下单率', '58.5%', 'F3/F2'),
            ('支付率', '79.5%', 'F4/F3'),
            ('累计转化率', '约3.4%', 'F4/F0'),
            ('热区CTR中位数', '约5.0%', '10热区加权'),
            ('商详页加载时长', 'P75≈1.6s', '移动端网络环境中位')],
           [24, 22, 90])
save(wb, ATT, '附件04_页面版本与上线规则.xlsx')

# ============ 附件05 监控口径与归因方法 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'KPI阈值与预警'
fill_sheet(ws, '漏斗健康度KPI阈值（基准/预警/红灯）',
           ['KPI', '口径公式', '基准', '预警(黄)', '红灯', '说明'],
           [(n, f, f'{b:g}%', f'<{w:g}%', f'<{r:g}%', '低于预警触发环节归因复盘')
            for n, f, b, w, r in KPI_DEF] +
           [('KPI-06 数据质量', '埋点覆盖率+归因样本分层覆盖', '埋点≥99.5%；归因覆盖T0→F1≥0.15%、T1→F2≥0.8%、T2→F3≥2.5%、T3→F4≥6%',
             '任一项低于下限', '埋点<99%', '覆盖不足时指标标注「数据待补」')],
           [16, 52, 34, 12, 12, 56])
ws = wb.create_sheet('归因方法说明')
fill_sheet(ws, '漏斗归因与热区归因方法',
           ['方法项', '口径'],
           [('漏斗归因', '会话级首次触点归因：会话内首页→商详→加购→下单→支付链式嵌套；会话超时30分钟结束；同一用户多会话分别计数。'),
            ('热区归因', '直接点击归因（热区点击人次）+首次点击主归因（F1会话按首个点击热区分割）；跨热区会话不重复计入F1。'),
            ('流失归因', '环节流失原因来自流失会话回访调研+客服工单/行为日志标签复核；归因样本数/环节流失人数=样本覆盖率，分层底线见KPI-06，不外推为全量归因。'),
            ('版本对比', 'V1/V2为不同时期对照；结论区分「结构性改善」与「流量结构差异」，不做因果断言；若需因果结论须另设随机A/B。'),
            ('数据边界', '门店扫码来源存在±2%归因误差；跨境业务会话单独标记不计入；估算GMV仅作量级参考不作财务结论。')],
           [16, 120])
ws = wb.create_sheet('预警与报告节奏')
fill_sheet(ws, '预警规则与报告节奏',
           ['类型', '规则', '频率', '责任方'],
           [('黄灯预警', '任一KPI进入预警区间→48小时内输出环节归因初步结论', '周报', '店铺运营数据组'),
            ('红灯预警', '任一KPI进入红灯区间→24小时内升级店铺运营负责人+产品', '实时', '店铺运营负责人'),
            ('版本复盘', '大促/改版后7日与14日两节点做版本对比复盘', '版本节点', '店铺页面运营'),
            ('热区巡检', '单热区CTR环比下降>15%或曝光率异常→热区专项排查', '周报', '页面运营'),
            ('报告节奏', '日报=漏斗异常监控；周报=维度诊断与热区归因；月报=版本/品类结构复盘', '—', '店铺运营中心')],
           [14, 78, 12, 24])
save(wb, ATT, '附件05_监控口径与归因方法.xlsx')

# ============ 交付物：首页→商详转化漏斗与热区归因分析报告 ============
V1R = stage_rates_for(VER_AGG['V1'])
V2R = stage_rates_for(VER_AGG['V2'])
TR = stage_rates_for(TOTAL)
D_R1 = round(V2R['r1'] - V1R['r1'], 1)
D_R2 = round(V2R['r2'] - V1R['r2'], 1)
D_R3 = round(V2R['r3'] - V1R['r3'], 1)
D_R4 = round(V2R['r4'] - V1R['r4'], 1)
D_CUM = round(V2R['rcum'] - V1R['rcum'], 1)
# 热区关键对比
z_v1 = {z['zone']: z for z in ZONE_ROWS if z['version'] == 'V1'}
z_v2 = {z['zone']: z for z in ZONE_ROWS if z['version'] == 'V2'}
Z03_EXP_DELTA = z_v2['Z03']['exposure'] - z_v1['Z03']['exposure']
Z03_SHARE_V1 = z_v1['Z03']['primary_share']
Z03_SHARE_V2 = z_v2['Z03']['primary_share']
TOP_ZONE_V2 = max(z_v2.values(), key=lambda z: z['primary_share'])
TOP_ZONE_V2_NAME = TOP_ZONE_V2['name']
TOP3_V2_SHARE = round(sum(sorted((z['primary_share'] for z in z_v2.values()), reverse=True)[:3]), 1)
# 设备/来源关键结论
pc_cum = stage_rates_for(DEV_AGG['pc'])['rcum']
app_cum = stage_rates_for(DEV_AGG['app'])['rcum']
mini_cum = stage_rates_for(DEV_AGG['mini'])['rcum']
paid_cum = stage_rates_for(SRC_AGG['paid'])['rcum']
organic_cum = stage_rates_for(SRC_AGG['organic'])['rcum']
member_cum = stage_rates_for(SRC_AGG['member'])['rcum']
store_cum = stage_rates_for(SRC_AGG['store'])['rcum']
paid_ctr = stage_rates_for(SRC_AGG['paid'])['r1']
store_ctr = stage_rates_for(SRC_AGG['store'])['r1']
member_ctr = stage_rates_for(SRC_AGG['member'])['r1']

wb = openpyxl.Workbook()
ws = wb.active
ws.title = '分析总览与结论'
kv_sheet(ws, f'{BRAND} · 首页→商详转化漏斗与热区归因分析报告（报告日{REPORT_DATE}，数据窗口{PERIOD}）', [
    ('分析范围', f'官方商城App/微信小程序/PC网页首页→商详漏斗，{PERIOD}共30天；V1旧版（09-01~14）与V2新版（09-15~30）不同时期对照；会话级首次触点归因，漏斗五环节严格嵌套'),
    ('漏斗总账', f'首页曝光{TOTAL["f0"]:,}会话→商详进入{TOTAL["f1"]:,}（点击率{TR["r1"]}%）→加购{TOTAL["f2"]:,}（{TR["r2"]}%）→下单{TOTAL["f3"]:,}（{TR["r3"]}%）→支付{TOTAL["f4"]:,}（{TR["r4"]}%）；累计转化{TR["rcum"]}%'),
    ('核心发现1', f'V2新版首页全环节转化优于V1：点击率{V1R["r1"]}%→{V2R["r1"]}%（+{D_R1}pp）、加购率{V1R["r2"]}%→{V2R["r2"]}%（+{D_R2}pp）、下单率{V1R["r3"]}%→{V2R["r3"]}%（+{D_R3}pp）、支付率{V1R["r4"]}%→{V2R["r4"]}%（+{D_R4}pp）、累计{V1R["rcum"]}%→{V2R["rcum"]}%（+{D_CUM}pp）；最大增量来自点击环节（秒杀楼层前移）'),
    ('核心发现2', f'热区归因：搜索入口（Z10）为V2第一大商详入口（首次归因占比{z_v2["Z10"]["primary_share"]}%），金刚区（Z02）第二（{z_v2["Z02"]["primary_share"]}%），前三大热区合计贡献{TOP3_V2_SHARE}%商详进入；V2秒杀楼层（Z03）曝光人次{z_v1["Z03"]["exposure"]:,}→{z_v2["Z03"]["exposure"]:,}（+{Z03_EXP_DELTA:,}）、首次归因占比{Z03_SHARE_V1}%→{Z03_SHARE_V2}%'),
    ('核心发现3', f'流量质量分化：付费投放点击率{paid_ctr}%最高但累计转化{paid_cum}%垫底；门店扫码点击率{store_ctr}%最低但累计{store_cum}%居前列；会员召回累计{member_cum}%最优；自然搜索累计{organic_cum}%次低'),
    ('健康度结论', f'五项KPI合计口径全部绿灯；V2各环节均达基准；最大流失环节为T0→F1（曝光未进商详{STAGE_DROPS[0]:,}会话，占比{rate(STAGE_DROPS[0], TOTAL["f0"])}%），其次为T1→F2加购前流失{STAGE_DROPS[1]:,}会话；估算GMV约{TOTAL_GMV / 10000:.1f}万元/月'),
])
ws = wb.create_sheet('漏斗健康度总评')
rows = [(n, f, vname, f'{v}%', f'基准≥{b:g}%/预警<{w:g}%/红灯<{r:g}%', l)
        for n, f, vname, v, b, w, r, l in KPI_ROWS]
fill_sheet(ws, '漏斗健康度总评（V1/V2/合计 vs KPI阈值）',
           ['KPI', '口径', '版本', '实际值', '阈值', '状态'], rows, [18, 14, 8, 10, 34, 10])
ws = wb.create_sheet('版本对比分析')
rows = [
    ('F0首页曝光', VER_AGG['V1']['f0'], VER_AGG['V2']['f0'], '日均',
     f'{VER_AGG["V1"]["f0"] / 14:,.0f}', f'{VER_AGG["V2"]["f0"] / 16:,.0f}'),
    ('F1商详进入', VER_AGG['V1']['f1'], VER_AGG['V2']['f1'], '会话', '', ''),
    ('点击率%', V1R['r1'], V2R['r1'], f'+{D_R1}pp', '', ''),
    ('F2加购', VER_AGG['V1']['f2'], VER_AGG['V2']['f2'], '会话', '', ''),
    ('加购率%', V1R['r2'], V2R['r2'], f'+{D_R2}pp', '', ''),
    ('F3下单', VER_AGG['V1']['f3'], VER_AGG['V2']['f3'], '会话', '', ''),
    ('下单率%', V1R['r3'], V2R['r3'], f'+{D_R3}pp', '', ''),
    ('F4支付', VER_AGG['V1']['f4'], VER_AGG['V2']['f4'], '会话', '', ''),
    ('支付率%', V1R['r4'], V2R['r4'], f'+{D_R4}pp', '', ''),
    ('累计转化率%', V1R['rcum'], V2R['rcum'], f'+{D_CUM}pp', '', ''),
]
fill_sheet(ws, 'V1旧版 vs V2新版漏斗对比（不同时期对照，非随机A/B因果）',
           ['指标', 'V1(09-01~14)', 'V2(09-15~30)', '变化', 'V1日均', 'V2日均'], rows,
           [16, 14, 14, 10, 12, 12])
ws = wb.create_sheet('版本对比结论')
fill_sheet(ws, '版本对比结论与口径声明', ['结论项', '内容'], [
    ('改善归因', 'Z03秒杀楼层前移（曝光率0.42→0.68）+Z01新素材+商品卡信息密度提升，主要拉动点击环节；下游环节改善幅度递减，说明流量质量未同步提升'),
    ('流量结构干扰', 'V2窗口覆盖09-22~30双11预热高峰，付费投放占比上升、自然占比下降，累计转化提升可能部分来自结构变化而非页面本身'),
    ('口径声明', 'V1/V2为不同时期对照；若要因果结论须另设随机A/B实验并控制流量结构'),
], [16, 120])
ws = wb.create_sheet('设备维度诊断')
rows = []
for dk, dname in DEVICES:
    a = DEV_AGG[dk]
    sr = funnel_rates(a)
    rows.append((dname, a['f0'], rate(a['f0'], TOTAL['f0']), rate(a['f1'], a['f0']),
                 sr[1], sr[2], sr[3], sr[4]))
fill_sheet(ws, '设备维度漏斗诊断（转化率%）',
           ['设备', 'F0曝光', '曝光占比%', '点击率%', '加购率%', '下单率%', '支付率%', '累计转化率%'],
           rows, [12, 11, 10, 9, 9, 9, 9, 12])
ws = wb.create_sheet('流量来源诊断')
rows = []
for sk, sname in SOURCES:
    a = SRC_AGG[sk]
    sr = funnel_rates(a)
    rows.append((sname, a['f0'], rate(a['f0'], TOTAL['f0']), rate(a['f1'], a['f0']),
                 sr[1], sr[2], sr[3], sr[4]))
fill_sheet(ws, '流量来源维度漏斗诊断（转化率%）',
           ['来源', 'F0曝光', '曝光占比%', '点击率%', '加购率%', '下单率%', '支付率%', '累计转化率%'],
           rows, [26, 11, 10, 9, 9, 9, 9, 12])
ws = wb.create_sheet('周度趋势')
rows = [(w['wid'], w['label'], w['version'], w['f0'], rate(w['f1'], w['f0']), w['r2'], w['r3'], w['r4'], w['rcum'])
        for w in WINDOW_ROWS]
fill_sheet(ws, '周度窗口漏斗趋势（转化率%）',
           ['窗口', '日期', '版本', 'F0曝光', '点击率%', '加购率%', '下单率%', '支付率%', '累计转化率%'], rows,
           [8, 12, 8, 11, 9, 9, 9, 9, 12])
ws = wb.create_sheet('热区归因分析')
rows = []
for z in ZONES:
    zid = z[0]
    v1 = z_v1[zid]
    v2 = z_v2[zid]
    rows.append((zid, z[1], z[2], v1['ctr'], v2['ctr'], f"{v1['target']:.1f}",
                 v1['primary_share'], v2['primary_share'],
                 v2['primary'] - v1['primary'], z[9]))
fill_sheet(ws, '热区归因对比（CTR%/首次归因占比%；归因会话变化=V2-V1）',
           ['热区', '名称', '类型', 'V1 CTR%', 'V2 CTR%', '目标CTR%', 'V1归因占比%', 'V2归因占比%',
            '归因会话变化', '备注'], rows, [8, 20, 10, 9, 9, 10, 12, 12, 13, 40])
ws = wb.create_sheet('热区归因结论')
fill_sheet(ws, '热区归因结论', ['结论项', '内容'], [
    ('第一大入口', f'V2版本下{TOP_ZONE_V2_NAME}首次归因占比最高（{TOP_ZONE_V2["primary_share"]}%）；前三大热区（搜索/金刚区/Banner）合计贡献{TOP3_V2_SHARE}%商详进入'),
    ('最大赢家', f'Z03限时秒杀楼层：V2前移后曝光{z_v1["Z03"]["exposure"]:,}→{z_v2["Z03"]["exposure"]:,}人次，首次归因占比{Z03_SHARE_V1}%→{Z03_SHARE_V2}%，归因会话净增{z_v2["Z03"]["primary"] - z_v1["Z03"]["primary"]:,}'),
    ('高意向低点击', 'Z10搜索入口CTR最高（8%+）且归因占比第二，但曝光率仅70%+；Z09会员楼层曝光与归因双低，建议下期重排或并入权益位'),
    ('CTR与归因背离', 'Z02金刚区CTR高但V2归因占比下降（6宫格分流）；Z05纸尿裤楼层归因稳定，核心品类承接有效'),
], [16, 120])
ws = wb.create_sheet('环节归因与行动建议')
rows = []
for t in TRANSITION_ROWS:
    top3 = sorted(t['reasons'], key=lambda x: -x[1])[:3]
    top_txt = '；'.join(f'{n}({c}人/{sh}%)' for n, c, sh in top3)
    rows.append((t['t'], t['desc'], f'{t["drop"]:,}', f'{t["sample"]:,}({t["coverage"]}%)', top_txt))
fill_sheet(ws, '环节流失归因诊断（归因样本口径，非全量外推）',
           ['环节转化', '流失描述', '环节流失人数', '归因样本(覆盖率)', 'Top3流失原因'], rows,
           [12, 20, 14, 22, 90])
fill_sheet(ws, '健康度预警与行动建议', ['事项', '结论/建议', '优先级', '责任方/时限'], [
    ('T0→F1最大流失', f'曝光未进商详{STAGE_DROPS[0]:,}会话（{rate(STAGE_DROPS[0], TOTAL["f0"])}%）；Top原因=找不到目标商品24%+信息过载18%+价格预期不符15%；建议优化搜索直达路径与楼层信息密度', 'P0', '店铺页面运营/2周内'),
    ('T1→F2加购前流失', f'商详未加购{STAGE_DROPS[1]:,}会话；Top=价格顾虑22%+评价不足18%；建议商详页首屏露出券后价与销量背书', 'P0', '商品运营+页面运营/同步'),
    ('付费流量质量', f'付费投放点击率{paid_ctr}%最高但累计{paid_cum}%垫底；建议压降低效计划、提高会员召回（累计{member_cum}%）与门店扫码（累计{store_cum}%）占比', 'P1', '投放团队/下季度预算'),
    ('Z09会员楼层', '曝光率45%、归因占比1%，双低迷；建议重排至权益浮层或并入Z02金刚区', 'P1', '页面运营/下版本'),
    ('品类结构', '纸尿裤/奶粉转化效率指数>1.1为高效品类，玩具童车0.75偏低；建议玩具楼层增加实拍视频与尺码指南降低决策成本', 'P1', '品类运营/持续'),
    ('监控机制', '五项KPI周报监控；版本改版后7/14日复盘；单热区CTR环比降>15%触发专项排查；归因覆盖率达分层底线', 'P0', '店铺运营数据组/即刻执行'),
    ('数据质量说明', f'门店扫码归因±2%误差；跨境会话单独标记；估算GMV约{TOTAL_GMV / 10000:.1f}万元仅作量级参考；V1/V2为同期对照非因果', '—', '数据工程/持续'),
], [18, 100, 10, 40])
save(wb, DEL, '首页到商详转化漏斗与热区归因分析报告.xlsx')

# ============ stats.json ============
def agg_block(a):
    return OrderedDict([('f0', a['f0']), ('f1', a['f1']), ('f2', a['f2']),
                        ('f3', a['f3']), ('f4', a['f4'])] +
                       [(k, v) for k, v in zip(['r1', 'r2', 'r3', 'r4', 'rcum'], funnel_rates(a))])


def zone_row(zid, vk):
    return next(r for r in ZONE_ROWS if r['zone'] == zid and r['version'] == vk)


def zone_block(zid, vk):
    r = zone_row(zid, vk)
    return OrderedDict([('exposure', r['exposure']), ('clicks', r['clicks']), ('ctr', r['ctr']),
                        ('primary', r['primary']), ('primary_share', r['primary_share'])])


ZONE_STATS = OrderedDict((zid, OrderedDict([
    ('name', next(z[1] for z in ZONES if z[0] == zid)),
    ('v1', zone_block(zid, 'V1')), ('v2', zone_block(zid, 'V2'))]))
    for zid, *_ in ZONES)

stats = OrderedDict([
    ('report_date', REPORT_DATE), ('brand', BRAND), ('period', PERIOD),
    ('scope', OrderedDict([
        ('versions', [v[0] for v in VERSIONS]), ('devices', len(DEVICES)),
        ('sources', len(SOURCES)), ('cells', len(CELLS)), ('zones', len(ZONES))])),
    ('total', agg_block(TOTAL)),
    ('versions', OrderedDict((vk, agg_block(VER_AGG[vk])) for vk, *_ in VERSIONS)),
    ('devices', OrderedDict((dk, agg_block(DEV_AGG[dk])) for dk, _ in DEVICES)),
    ('sources', OrderedDict((sk, agg_block(SRC_AGG[sk])) for sk, _ in SOURCES)),
    ('version_delta', OrderedDict([('d_r1', D_R1), ('d_r2', D_R2), ('d_r3', D_R3),
                                    ('d_r4', D_R4), ('d_cum', D_CUM)])),
    ('zones', ZONE_STATS),
    ('categories', OrderedDict((c['name'], OrderedDict([('aov', c['aov']),
        ('add_share', c['add_share']), ('pay_share', c['pay_share']),
        ('add_sessions', c['add_sessions']), ('pay_sessions', c['pay_sessions']),
        ('gmv', c['gmv']), ('eff_index', c['eff_index'])])) for c in CAT_ROWS)),
    ('est_gmv', TOTAL_GMV), ('est_gmv_wan', round(TOTAL_GMV / 10000, 1)),
    ('attribution', OrderedDict([(t['t'], OrderedDict([('drop', t['drop']), ('sample', t['sample']),
        ('coverage_pct', t['coverage'])])) for t in TRANSITION_ROWS])),
    ('stage_drops', OrderedDict([('t0_f1', STAGE_DROPS[0]), ('t1_f2', STAGE_DROPS[1]),
                                  ('t2_f3', STAGE_DROPS[2]), ('t3_f4', STAGE_DROPS[3])])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; total funnel:', stats['total'])
print('version delta:', stats['version_delta'])
print('est_gmv_wan:', stats['est_gmv_wan'])
