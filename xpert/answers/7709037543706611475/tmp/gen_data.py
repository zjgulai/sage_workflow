#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037543706611475 编排店铺商品模块（P2 meta_hit=false）
# 场景：棉朵BloomBaby 官方商城「纸尿裤」品类页商品模块编排——
# 楼层/模块清单+每层转化目标+移动端优先约束、商品坑位规则（固定/算法/广告）、
# 推荐算法分层、N9+A1 广告混排、曝光去重 D1~D6、模块级转化漏斗预估。
# 全部派生数字由本脚本从底账参数重算，不硬编码进 answer.json。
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
CATEGORY = '纸尿裤'
PAGE = '官方商城APP/小程序「纸尿裤」品类页'
EFFECTIVE_DATE = '2026-05-01'
PROMO_WINDOW = '2026-05-06~2026-05-09（五一大促期）'
BASE_WINDOW = '2026-04-01~2026-04-30（30天基线）'
UNITS_PER_ORDER = 1.15  # 纸尿裤件/单换算系数（库存动销件→订单口径）


def r2(x):
    return round(x + 1e-9, 2)


def pct1(a, b):
    return round(a / b * 100 + 1e-9, 1)


def iround(x):
    return int(x + 0.5)


def fmt_int(x):
    return f'{x:,.0f}'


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
    fill_sheet(ws, title, ['项目', '内容'], rows, [22, 120])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


# ============ 流量基线（输入） ============
# 移动端UV 118万、PV/UV=1.62；PC端UV 30.5万、PV/UV=1.68；统计窗口2026-04-01~04-30。
TRAFFIC = OrderedDict([
    ('M', OrderedDict(code='M', name='移动端APP/小程序', uv=1180000, pv_per_uv=1.62)),
    ('P', OrderedDict(code='P', name='PC端官网', uv=305000, pv_per_uv=1.68)),
])
PV = {d: OrderedDict(TRAFFIC)[d]['uv'] * OrderedDict(TRAFFIC)[d]['pv_per_uv'] for d in TRAFFIC}
UV_TOTAL = sum(v['uv'] for v in TRAFFIC.values())
PV_TOTAL = sum(PV.values())

# ============ 楼层清单（输入） ============
# kind: 工具/营销组件/导航/商品模块/内容聚合/内容/权益；conv: 该层转化目标；
# mobile_note: 移动端优先约束。商品模块另有坑位结构（MODULES）。
FLOORS = [
    ('F01', '搜索与筛选区', '工具', '顶部吸顶', '左侧筛选栏', '搜索发起率≥17.0%/UV；筛选使用率≥22%',
     '触控热区≥44px；单手可达；不新增独立屏高'),
    ('F02', '大促Banner楼层', '营销组件', '首屏轮播1张', '顶部Banner条', 'Banner CTR≥3.6%；落地页承接率≥8%',
     '首屏可见；图片≤200KB；加载≤1.2s'),
    ('F03', '快捷入口栏', '导航', '1行4入口', '1行6入口', '入口点击率≥6.5%/PV',
     '行高≤48px；不占独立屏高'),
    ('F04', '热销排行榜', '商品模块', '12坑/2屏(6坑/屏)', '20坑/2屏(10坑/屏)', '商品CTR≥5.7%；加购率≥12.5%',
     '榜标首屏可见；固定坑置顶'),
    ('F05', '新品上市', '商品模块', '6坑/1屏', '10坑/1屏', '商品CTR≥4.4%；新品加购率≥13.5%',
     '「新品」角标上架≤30天自动摘除'),
    ('F06', '猜你喜欢', '商品模块', '30坑/5屏', '50坑/5屏', '自然CTR≥4.8%；广告CTR≥6.3%',
     '无限懒加载；每屏广告≤1坑；广告角标合规'),
    ('F07', '大促尖货', '商品模块', '6坑/1屏', '10坑/1屏', '商品CTR≥6.1%；大促加购率≥14.0%',
     '大促价签+库存水位实时刷新'),
    ('F08', '品牌馆', '内容聚合', '4品牌卡', '6品牌卡', '品牌卡CTR≥2.4%',
     '卡片≤2行文案；不超过1屏'),
    ('F09', '育儿指南', '内容', '2内容卡', '3内容卡', '内容卡CTR≥1.8%',
     '最多1屏；不阻塞商品瀑布流'),
    ('F10', '底部权益栏', '营销组件', '吸底1行', '底部横条', '权益领取点击≥4.5%/UV',
     '吸底不遮挡商品坑位；可一键收起'),
]
PRODUCT_MODULES = ['F04', 'F05', 'F06', 'F07']

# ============ 商品模块坑位结构（输入） ============
# slots: 模块总坑位（移动/PC）；fixed: 运营固定坑位；alg: 算法填充坑位；
# ad: 广告坑位（仅F06）。fixed+alg+ad=slots。
MODULES = OrderedDict([
    ('F04', OrderedDict(name='热销排行榜', slots={'M': 12, 'P': 20}, fixed={'M': 3, 'P': 5},
                        alg={'M': 9, 'P': 15}, ad={'M': 0, 'P': 0})),
    ('F05', OrderedDict(name='新品上市', slots={'M': 6, 'P': 10}, fixed={'M': 1, 'P': 2},
                        alg={'M': 5, 'P': 8}, ad={'M': 0, 'P': 0})),
    ('F06', OrderedDict(name='猜你喜欢', slots={'M': 30, 'P': 50}, fixed={'M': 0, 'P': 0},
                        alg={'M': 27, 'P': 45}, ad={'M': 3, 'P': 5})),
    ('F07', OrderedDict(name='大促尖货', slots={'M': 6, 'P': 10}, fixed={'M': 4, 'P': 6},
                        alg={'M': 2, 'P': 4}, ad={'M': 0, 'P': 0})),
])
for mid, m in MODULES.items():
    for d in ('M', 'P'):
        assert m['fixed'][d] + m['alg'][d] + m['ad'][d] == m['slots'][d], mid
SLOTS_TOTAL = {d: sum(m['slots'][d] for m in MODULES.values()) for d in ('M', 'P')}
NATURAL_SLOTS = {d: sum(m['slots'][d] - m['ad'][d] for m in MODULES.values()) for d in ('M', 'P')}
AD_SLOTS = {d: sum(m['ad'][d] for m in MODULES.values()) for d in ('M', 'P')}

# ============ 商品池底账（输入） ============
# 自营在售200 SKU=4系列；广告位商品24个（自营子集，CPC计费）；新品池22；大促尖货池18。
SERIES = OrderedDict([
    ('CS', OrderedDict(name='初生守护', sizes=['NB', 'S', 'M'], price_band=(128, 188))),
    ('DR', OrderedDict(name='日夜护航', sizes=['M', 'L', 'XL', 'XXL'], price_band=(145, 215))),
    ('WY', OrderedDict(name='云感轻薄', sizes=['L', 'XL', 'XXL'], price_band=(168, 238))),
    ('HW', OrderedDict(name='海外臻选', sizes=['NB', 'S', 'M', 'L', 'XL', 'XXL'], price_band=(218, 328))),
])
# 系列汇总：sku数/日均动销件/可售库存件/加权均价
POOL_SERIES = [
    ('CS', '初生守护', 52, 1240, 9800, 158.0),
    ('DR', '日夜护航', 58, 1860, 15200, 182.0),
    ('WY', '云感轻薄', 48, 1260, 11400, 203.0),
    ('HW', '海外臻选', 42, 1040, 8600, 268.0),
]
# 尺码段分布（合计200）与价格带分布（合计200）——两维勾稽断言
SIZE_DIST = OrderedDict([('NB', 20), ('S', 28), ('M', 44), ('L', 48), ('XL', 38), ('XXL', 22)])
BAND_DIST = OrderedDict([('B1<150元', 42), ('B2 150-199元', 64), ('B3 200-249元', 64), ('B4≥250元', 30)])
POOL_TOTAL_SKU = sum(x[2] for x in POOL_SERIES)
POOL_DAILY_UNITS = sum(x[3] for x in POOL_SERIES)
POOL_STOCK_UNITS = sum(x[4] for x in POOL_SERIES)
POOL_AVG_PRICE = r2(sum(x[2] * x[5] for x in POOL_SERIES) / POOL_TOTAL_SKU)
# 系列×尺码段 SKU数（合计=各系列sku数=200）
SERIES_SIZE = {
    'CS': OrderedDict([('NB', 14), ('S', 20), ('M', 18)]),
    'DR': OrderedDict([('M', 16), ('L', 22), ('XL', 12), ('XXL', 8)]),
    'WY': OrderedDict([('L', 18), ('XL', 20), ('XXL', 10)]),
    'HW': OrderedDict([('NB', 6), ('S', 8), ('M', 10), ('L', 8), ('XL', 6), ('XXL', 4)]),
}
# 系列×价格带 SKU数（合计=各系列sku数=200）
SERIES_BAND = {
    'CS': OrderedDict([('B1<150元', 30), ('B2 150-199元', 18), ('B3 200-249元', 4), ('B4≥250元', 0)]),
    'DR': OrderedDict([('B1<150元', 12), ('B2 150-199元', 30), ('B3 200-249元', 14), ('B4≥250元', 2)]),
    'WY': OrderedDict([('B1<150元', 0), ('B2 150-199元', 16), ('B3 200-249元', 26), ('B4≥250元', 6)]),
    'HW': OrderedDict([('B1<150元', 0), ('B2 150-199元', 0), ('B3 200-249元', 20), ('B4≥250元', 22)]),
}

# ============ 关键SKU明细（输入） ============
# 固定坑位名单：F04前5（移动取前3）、F05钉位1、F07前6（移动取前4）。
PIN_F04 = [
    ('BB-DR-M-0201', '日夜护航 M码 72片×1包', 'DR', 'M', 189.0, 46, 620, 210),
    ('BB-WY-L-0302', '云感轻薄 L码 84片×1包', 'WY', 'L', 218.0, 38, 480, 160),
    ('BB-HW-XL-0403', '海外臻选 XL码 90片×1包', 'HW', 'XL', 298.0, 22, 260, 120),
    ('BB-CS-S-0104', '初生守护 S码 68片×1包', 'CS', 'S', 148.0, 52, 700, 240),
    ('BB-DR-L-0205', '日夜护航 L码 78片×1包', 'DR', 'L', 196.0, 41, 560, 200),
]
PIN_F05 = [
    ('BB-CS-NB-0119', '初生守护 NB码 62片×1包·五一首发', 'CS', 'NB', 138.0, 35, 300, 12),
]
PIN_F07 = [
    ('BB-DR-M-0210', '日夜护航 M码 72片×1包·五一尖货', 'DR', 'M', 179.0, 64, 540, 95),
    ('BB-WY-L-0311', '云感轻薄 L码 84片×1包·五一尖货', 'WY', 'L', 208.0, 57, 430, 88),
    ('BB-HW-M-0406', '海外臻选 M码 76片×1包·五一尖货', 'HW', 'M', 268.0, 33, 210, 76),
    ('BB-CS-M-0112', '初生守护 M码 70片×1包·五一尖货', 'CS', 'M', 168.0, 49, 380, 102),
    ('BB-DR-XL-0207', '日夜护航 XL码 88片×1包·五一尖货', 'DR', 'XL', 212.0, 36, 300, 84),
    ('BB-WY-XL-0315', '云感轻薄 XL码 92片×1包·五一尖货', 'WY', 'XL', 232.0, 29, 240, 71),
]
ALL_PINS = [r[0] for r in PIN_F04] + [r[0] for r in PIN_F05] + [r[0] for r in PIN_F07]
assert len(ALL_PINS) == len(set(ALL_PINS)) == 12


def gen_skus(prefix_seq, series_cycle, size_pool, n, days_lo, days_hi,
             daily_lo, daily_hi, stock_days_lo, stock_days_hi, tag=''):
    """确定性生成SKU行：(seq,series,size,name,price,daily,stock,days)。
    售价落在所属系列价格带内；动销/库存/上架天数按序号取模派生。"""
    rows = []
    for i in range(n):
        seq = prefix_seq + i
        ser = series_cycle[i % len(series_cycle)]
        size = size_pool[i % len(size_pool)]
        if size not in SERIES[ser]['sizes']:
            size = SERIES[ser]['sizes'][i % len(SERIES[ser]['sizes'])]
        price_lo, price_hi = SERIES[ser]['price_band']
        price = round(price_lo + (seq * 37 % 1000) / 1000 * (price_hi - price_lo), 1)
        daily = daily_lo + (seq * 13 + i * 7) % (daily_hi - daily_lo + 1)
        days = days_lo + (seq * 11 + i * 5) % (days_hi - days_lo + 1)
        stock = daily * (stock_days_lo + (seq * 7 + i * 3) % (stock_days_hi - stock_days_lo + 1))
        name = f'{SERIES[ser]["name"]} {size}码 {60 + seq % 40}片×1包{tag}'
        rows.append((f'BB-{ser}-{size}-{seq:04d}', name, ser, size, price, daily, stock, days))
    return rows


# 新品池22：BB-CS-NB-0119钉位 + 生成21个（上架≤30天）
NEW_POOL = [PIN_F05[0]] + gen_skus(2601, ['CS', 'DR', 'WY', 'HW'], ['NB', 'S', 'M', 'L', 'XL'], 21,
                                  3, 29, 9, 42, 8, 18, tag='·新品')
# 大促尖货池18：PIN_F07六个 + 生成12个（上架20~75天）
PROMO_POOL = PIN_F07 + gen_skus(2701, ['CS', 'DR', 'WY', 'HW'], ['S', 'M', 'L', 'XL'], 12,
                                20, 75, 26, 68, 10, 22, tag='·五一尖货')
# 广告位商品池24：自营SKU标记信息流广告位（CPC计费），覆盖4系列
AD_POOL = gen_skus(2801, ['CS', 'DR', 'WY', 'HW'], ['NB', 'S', 'M', 'L', 'XL', 'XXL'], 24,
                   45, 210, 18, 55, 9, 20, tag='·广告位')
assert len(NEW_POOL) == 22 and len(PROMO_POOL) == 18 and len(AD_POOL) == 24
# 全部池内SKU校验：系列合法、尺码在系列尺码集内、售价在系列价格带内
for code, name, ser, size, price, daily, stock, days in NEW_POOL + PROMO_POOL + AD_POOL:
    assert ser in SERIES and size in SERIES[ser]['sizes'], (code, ser, size)
    lo, hi = SERIES[ser]['price_band']
    assert lo <= price <= hi, (code, price, lo, hi)
for code, name, ser, size, price, daily, stock, days in PIN_F04 + PIN_F05 + PIN_F07:
    lo, hi = SERIES[ser]['price_band']
    assert lo <= price <= hi, (code, price, lo, hi)

# ============ 推荐算法（输入） ============
# recall: 召回逻辑；filter: 过滤规则；rank: 排序公式；fallback: 兜底；need: 坑位需求（移动/PC算法坑）
ALGORITHMS = [
    OrderedDict(id='ALG-01', name='热销榜分', mod='F04',
                recall='近7日销量×支付转化率加权召回；候选=全池有货SKU',
                pool='自营在售200 SKU（剔除库存<3件与已占用坑位）',
                filter_='D1会话去重/D4已购排除/D5同屏多样性/D6库存≥3件',
                rank='score=近7日销量×支付转化率×价格带系数（B2/B3系数1.0，B1 0.9，B4 1.05）',
                fallback='候选不足→放宽至近30日动销窗重排',
                need={'M': 9, 'P': 15}),
    OrderedDict(id='ALG-02', name='新品分', mod='F05',
                recall='上架≤30天新品池召回',
                pool='新品池22 SKU（含钉位1/2个）',
                filter_='D1/D4/D5/D6同ALG-01；新品角标≤30天自动摘除',
                rank='score=近7日动销×新鲜度衰减（1-上架天数/30×0.5）',
                fallback='候选不足→模块显示「更多新品」入口，不硬填',
                need={'M': 5, 'P': 8}),
    OrderedDict(id='ALG-03', name='个性化分', mod='F06',
                recall='协同过滤60%+类目热度40%双路召回；候选=行为相似用户偏好交集∩有货',
                pool='自营在售200 SKU（剔除广告位已占用/D4已购/D6库存<3）',
                filter_='D1/D2广告互斥/D4/D5/D6；冷启动用户→热销榜兜底',
                rank='score=相关性分×转化预估分',
                fallback='召回不足→热销榜分结果回填；全冷启动→近7日热销Top',
                need={'M': 27, 'P': 45}),
    OrderedDict(id='ALG-04', name='大促聚合分', mod='F07',
                recall='大促尖货池按大促标签聚合召回',
                pool='大促尖货池18 SKU（含固定坑4/6个）',
                filter_='D1/D4/D6；大促价签与库存水位校验',
                rank='score=毛利率×库存周转效率（周转天数倒数）',
                fallback='候选不足→回填ALG-01热销榜结果',
                need={'M': 2, 'P': 4}),
]

# ============ 广告混排规则（输入） ============
AD_RULES = OrderedDict([
    ('block', 'N9+A1块结构：每9个自然商品坑位后接1个广告坑位'),
    ('positions', '移动端广告坑位={10,20,30}；PC端广告坑位={10,20,30,40,50}（每第10坑）'),
    ('ratio', 'F06模块广告坑位占比=移动3/30=10.0%、PC 5/50=10.0%；全页商品模块广告占比≈5.6%（≤10%上限）'),
    ('per_screen', '单屏（移动6坑/PC10坑）广告≤1坑'),
    ('pool', '广告位商品池24个自营SKU（信息流广告位，CPC计费）'),
    ('rank_ad', '广告坑位排序=相关性分×eCPM预估分，取广告池Top'),
    ('billing', 'CPC计费1.15元/点击；日预算上限12,000元→日点击上限10,434次'),
    ('label', '广告角标「广告」+广告主信息，符合《互联网广告管理办法》标识要求'),
    ('freq', 'D3：同一广告SKU对同一用户24h曝光≤2次；广告SKU不与同会话自然坑位重复（D2）'),
    ('ctr_assume', '自然商品CTR基线4.6%；广告位CTR假设6.0%（定向+素材优化预期，验收阈值≥自然105%）'),
])
AD_CPC = 1.15
AD_DAILY_BUDGET = 12000.0
AD_DAILY_CLICK_CAP = int(AD_DAILY_BUDGET / AD_CPC)

# ============ 曝光去重约束（输入） ============
DEDUP = [
    ('D1', '会话级SKU去重', '同一用户会话内，同一SKU在品类页全模块仅出现1次；固定坑位优先占用，算法池剔除已占用SKU'),
    ('D2', '广告-自然互斥', '广告位SKU不再进入同会话自然召回结果；自然SKU不重复进入广告位'),
    ('D3', '广告频控', '同一广告SKU对同一用户24h内曝光≤2次；同一广告计划日曝光封顶'),
    ('D4', '行为排除', '已加购/已下单未发货/近90天已购SKU从算法推荐池剔除；固定钉位保留展示但置「已购」角标'),
    ('D5', '同屏多样性', '同一屏（移动6坑/PC10坑）同系列≤3坑、同价格带≤4坑、同供应商≤1坑'),
    ('D6', '库存实时校验', '算法填充前校验可售库存≥3件且覆盖用户尺码段；不足顺延下一候选；固定坑位库存<1件即下架并告警'),
]

# ============ 转化漏斗基线（输入） ============
# reach: 模块到达率（PV口径）；exprate: 到达后有效曝光坑位完成率（固定模块）；
# feed_loaded: F06平均加载坑位数（屏数×每屏坑数），按N9+A1拆自然/广告；
# ctr/cart/order/pay: 曝光→点击→加购→下单→支付级间率；aov: 客单价（元/单）。
FUNNEL = [
    OrderedDict(mod='F04', sub='自然商品', dev_slots={'M': 12, 'P': 20},
                exprate={'M': 0.85, 'P': 0.80}, reach={'M': 0.66, 'P': 0.70},
                ctr=0.054, cart=0.125, order=0.310, pay=0.955, aov=176.0),
    OrderedDict(mod='F05', sub='自然商品', dev_slots={'M': 6, 'P': 10},
                exprate={'M': 0.92, 'P': 0.86}, reach={'M': 0.48, 'P': 0.52},
                ctr=0.042, cart=0.135, order=0.260, pay=0.940, aov=162.0),
    OrderedDict(mod='F06', sub='自然商品', feed_loaded={'M': 21.6, 'P': 40.0}, nat_share=0.90,
                reach={'M': 0.74, 'P': 0.78},
                ctr=0.046, cart=0.110, order=0.290, pay=0.950, aov=170.0),
    OrderedDict(mod='F06', sub='广告位', feed_loaded={'M': 21.6, 'P': 40.0}, ad_share=0.10,
                reach={'M': 0.74, 'P': 0.78},
                ctr=0.060, cart=0.105, order=0.295, pay=0.945, aov=156.0),
    OrderedDict(mod='F07', sub='自然商品', dev_slots={'M': 6, 'P': 10},
                exprate={'M': 0.88, 'P': 0.82}, reach={'M': 0.58, 'P': 0.62},
                ctr=0.058, cart=0.140, order=0.340, pay=0.960, aov=194.0),
]

# ============ 计算漏斗 ============
FUNNEL_ROWS = []
for f in FUNNEL:
    for d in ('M', 'P'):
        if 'feed_loaded' in f:
            loaded = f['feed_loaded'][d] * (f.get('nat_share', f.get('ad_share')))
        else:
            loaded = f['dev_slots'][d] * f['exprate'][d]
        imp = PV[d] * f['reach'][d] * loaded
        clk = imp * f['ctr']
        cart = clk * f['cart']
        order = cart * f['order']
        paid = order * f['pay']
        gmv = paid * f['aov']
        FUNNEL_ROWS.append(OrderedDict(
            mod=f['mod'], sub=f['sub'], dev=d, pv=PV[d], reach=f['reach'][d], loaded_slots=loaded,
            imp=imp, clk=clk, cart=cart, order=order, paid=paid, gmv=gmv))
        assert paid <= order <= cart <= clk <= imp

MOD_FUNNEL = OrderedDict()
for mid in MODULES:
    rows = [r for r in FUNNEL_ROWS if r['mod'] == mid]
    agg = OrderedDict((k, sum(r[k] for r in rows)) for k in
                      ['imp', 'clk', 'cart', 'order', 'paid', 'gmv'])
    agg['ctr'] = agg['clk'] / agg['imp']
    agg['cart_rate'] = agg['cart'] / agg['clk']
    agg['order_rate'] = agg['order'] / agg['cart']
    agg['pay_rate'] = agg['paid'] / agg['order']
    MOD_FUNNEL[mid] = agg

TOTAL_FUNNEL = OrderedDict((k, sum(r[k] for r in FUNNEL_ROWS)) for k in ['imp', 'clk', 'cart', 'order', 'paid', 'gmv'])
for k in ('ctr', 'cart_rate', 'order_rate', 'pay_rate'):
    pass
TOTAL_FUNNEL['ctr'] = TOTAL_FUNNEL['clk'] / TOTAL_FUNNEL['imp']
TOTAL_FUNNEL['cart_rate'] = TOTAL_FUNNEL['cart'] / TOTAL_FUNNEL['clk']
TOTAL_FUNNEL['order_rate'] = TOTAL_FUNNEL['order'] / TOTAL_FUNNEL['cart']
TOTAL_FUNNEL['pay_rate'] = TOTAL_FUNNEL['paid'] / TOTAL_FUNNEL['order']
TOTAL_AOV = TOTAL_FUNNEL['gmv'] / TOTAL_FUNNEL['paid']

# 类目动销勾稽：池日均动销件×30天÷件/单=月订单数；模块归因订单覆盖率
MONTHLY_UNITS = POOL_DAILY_UNITS * 30
CATEGORY_ORDERS = MONTHLY_UNITS / UNITS_PER_ORDER
COVERAGE = TOTAL_FUNNEL['paid'] / CATEGORY_ORDERS

# 广告价值勾稽：广告坑位曝光/点击/成交 vs 同曝光按自然商品口径的机会成本
AD_ROWS = [r for r in FUNNEL_ROWS if r['sub'] == '广告位']
AD_IMP = sum(r['imp'] for r in AD_ROWS)
AD_CLK = sum(r['clk'] for r in AD_ROWS)
AD_PAID = sum(r['paid'] for r in AD_ROWS)
AD_GMV = sum(r['gmv'] for r in AD_ROWS)
AD_DAILY_CLK = AD_CLK / 30
AD_DAILY_COST = AD_DAILY_CLK * AD_CPC
# 同等广告曝光若按自然商品漏斗（F06自然档）折算的机会成本GMV
NAT_ROW = [f for f in FUNNEL if f['mod'] == 'F06' and f['sub'] == '自然商品'][0]
OPP_GMV = sum(r['imp'] * NAT_ROW['ctr'] * NAT_ROW['cart'] * NAT_ROW['order'] * NAT_ROW['pay'] * NAT_ROW['aov']
              for r in AD_ROWS)
AD_VS_ORG = AD_GMV / OPP_GMV

# ============ 机械勾稽断言 ============
assert POOL_TOTAL_SKU == 200 and sum(SIZE_DIST.values()) == 200 and sum(BAND_DIST.values()) == 200
assert sum(sum(v.values()) for v in SERIES_SIZE.values()) == 200
assert sum(sum(v.values()) for v in SERIES_BAND.values()) == 200
for ser, sd in SERIES_SIZE.items():
    assert sum(sd.values()) == dict((s[0], s[2]) for s in POOL_SERIES)[ser]
for ser, bd in SERIES_BAND.items():
    assert sum(bd.values()) == dict((s[0], s[2]) for s in POOL_SERIES)[ser]
for d in ('M', 'P'):
    assert SLOTS_TOTAL[d] == (54 if d == 'M' else 90)
    assert AD_SLOTS[d] == (3 if d == 'M' else 5)
    assert NATURAL_SLOTS[d] == SLOTS_TOTAL[d] - AD_SLOTS[d]
# 广告坑位号：移动{10,20,30}、PC{10,20,30,40,50}（每第10坑）
assert [p for p in range(10, MODULES['F06']['slots']['M'] + 1, 10)] == [10, 20, 30]
assert [p for p in range(10, MODULES['F06']['slots']['P'] + 1, 10)] == [10, 20, 30, 40, 50]
# 池余量：最大端PC需90个唯一SKU（自然85+广告5），自营池200；广告池24≥PC广告5
assert POOL_TOTAL_SKU >= SLOTS_TOTAL['P']
assert len(AD_POOL) >= AD_SLOTS['P']
assert len(NEW_POOL) >= MODULES['F05']['alg']['P'] + MODULES['F05']['fixed']['P']
assert len(PROMO_POOL) >= MODULES['F07']['alg']['P'] + MODULES['F07']['fixed']['P']
# 固定坑SKU均在池内口径（编码前缀BB-且系列合法）
for code, *_ in PIN_F04 + PIN_F05 + PIN_F07:
    assert code.startswith('BB-') and code.split('-')[1] in SERIES
# 广告预算可行：预估日广告点击≤预算点击上限
assert AD_DAILY_CLK <= AD_DAILY_CLICK_CAP
assert 0.85 < COVERAGE < 1.0
# F06模块内广告占比=10%；全页商品模块广告占比=3/54≈5.6%/5/90≈5.6%
assert abs(MODULES['F06']['ad']['M'] / MODULES['F06']['slots']['M'] - 0.10) < 1e-9
assert abs(MODULES['F06']['ad']['P'] / MODULES['F06']['slots']['P'] - 0.10) < 1e-9
assert abs(AD_SLOTS['M'] / SLOTS_TOTAL['M'] - AD_SLOTS['P'] / SLOTS_TOTAL['P']) < 1e-9
assert AD_SLOTS['M'] / SLOTS_TOTAL['M'] < 0.10

# ============ 附件01 品类页楼层与模块清单 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '楼层清单'
rows = [(fid, name, kind, mv, pc, conv, note) for fid, name, kind, mv, pc, conv, note in FLOORS]
fill_sheet(ws, f'{BRAND} · 附件01 {PAGE}楼层与模块清单（{CATEGORY}）',
           ['楼层ID', '楼层/模块名', '类型', '移动端呈现', 'PC端呈现', '转化目标', '移动端优先约束'],
           rows, [8, 18, 12, 22, 18, 40, 52])
ws = wb.create_sheet('商品模块坑位总表')
rows = []
for mid in PRODUCT_MODULES:
    m = MODULES[mid]
    for d in ('M', 'P'):
        rows.append((mid, m['name'], TRAFFIC[d]['name'], m['slots'][d], m['fixed'][d], m['alg'][d],
                     m['ad'][d], f"{m['ad'][d] / m['slots'][d] * 100:.1f}%"))
rows.append(('合计', '商品模块', '移动端', SLOTS_TOTAL['M'], sum(MODULES[x]['fixed']['M'] for x in PRODUCT_MODULES),
             sum(MODULES[x]['alg']['M'] for x in PRODUCT_MODULES), AD_SLOTS['M'],
             f"{AD_SLOTS['M'] / SLOTS_TOTAL['M'] * 100:.1f}%"))
rows.append(('合计', '商品模块', 'PC端', SLOTS_TOTAL['P'], sum(MODULES[x]['fixed']['P'] for x in PRODUCT_MODULES),
             sum(MODULES[x]['alg']['P'] for x in PRODUCT_MODULES), AD_SLOTS['P'],
             f"{AD_SLOTS['P'] / SLOTS_TOTAL['P'] * 100:.1f}%"))
fill_sheet(ws, '商品模块坑位结构（固定+算法+广告=模块总坑位）',
           ['模块ID', '模块名', '端', '总坑位', '固定坑位', '算法坑位', '广告坑位', '广告占比'], rows,
           [8, 14, 10, 9, 10, 10, 9, 9])
ws = wb.create_sheet('流量基线')
kv_sheet(ws, f'流量基线口径（{BASE_WINDOW}）', [
    ('统计窗口', BASE_WINDOW),
    ('方案生效', f'{EFFECTIVE_DATE}上线；{PROMO_WINDOW}大促期按本方案执行'),
    ('移动端', f"UV={fmt_int(TRAFFIC['M']['uv'])}，PV/UV={TRAFFIC['M']['pv_per_uv']}，PV={fmt_int(PV['M'])}"),
    ('PC端', f"UV={fmt_int(TRAFFIC['P']['uv'])}，PV/UV={TRAFFIC['P']['pv_per_uv']}，PV={fmt_int(PV['P'])}"),
    ('合计', f"UV={fmt_int(UV_TOTAL)}，PV={fmt_int(PV_TOTAL)}；移动端PV占比{pct1(PV['M'], PV_TOTAL)}%（移动端优先）"),
    ('曝光口径', '商品卡片曝光=PV×模块到达率×有效曝光坑位数；F06按平均加载屏数×每屏坑数×N9+A1拆分自然/广告'),
    ('转化口径', '级间漏斗=曝光→点击→加购→下单→支付；支付率=支付成功订单/提交订单'),
])
save(wb, ATT, '附件01_品类页楼层与模块清单.xlsx')

# ============ 附件02 商品池与坑位底账 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '系列汇总'
rows = [(code, name, n, f'{fmt_int(daily)}件/日', f'{fmt_int(stock)}件', f'{price:.0f}元', f'{price * n / 10000:.1f}万元')
        for code, name, n, daily, stock, price in POOL_SERIES]
rows.append(('合计', '自营在售', POOL_TOTAL_SKU, f'{fmt_int(POOL_DAILY_UNITS)}件/日', f'{fmt_int(POOL_STOCK_UNITS)}件',
             f'{POOL_AVG_PRICE:.0f}元', f'{POOL_AVG_PRICE * POOL_TOTAL_SKU / 10000:.1f}万元'))
fill_sheet(ws, f'{BRAND} · 附件02 {CATEGORY}商品池系列汇总（自营在售{POOL_TOTAL_SKU} SKU）',
           ['系列代码', '系列名', 'SKU数', '日均动销', '可售库存', '加权均价', '库存金额'], rows,
           [10, 14, 9, 13, 12, 10, 12])
ws = wb.create_sheet('尺码与价格带')
size_rows = [(s, n, f'{pct1(n, POOL_TOTAL_SKU)}%') for s, n in SIZE_DIST.items()]
band_rows = [(b, n, f'{pct1(n, POOL_TOTAL_SKU)}%') for b, n in BAND_DIST.items()]
fill_sheet(ws, '尺码段分布（合计200 SKU）', ['尺码段', 'SKU数', '占比'], size_rows, [14, 10, 10])
ws2 = wb.create_sheet('价格带分布')
fill_sheet(ws2, '价格带分布（合计200 SKU）', ['价格带', 'SKU数', '占比'], band_rows, [16, 10, 10])
ws3 = wb.create_sheet('系列×尺码与价格带矩阵')
mrows = []
for ser in POOL_SERIES:
    code = ser[0]
    mrows.append((code, SERIES[code]['name'], 'SKU数', dict((k, v) for k, v in SERIES_SIZE[code].items()),
                  '价格带SKU数', dict((k, v) for k, v in SERIES_BAND[code].items())))
fill_sheet(ws3, '系列×尺码段/价格带交叉（两维合计均=200）',
           ['系列', '系列名', '维度', '尺码段分布', '维度', '价格带分布'],
           [(r[0], r[1], r[2], '、'.join(f'{k}{v}' for k, v in r[3].items()), r[4],
             '、'.join(f'{k}:{v}' for k, v in r[5].items())) for r in mrows],
           [8, 12, 8, 46, 12, 52])
ws = wb.create_sheet('固定坑位SKU')
pin_rows = []
for group, pins, take_m, take_p in [('F04热销榜固定坑', PIN_F04, 3, 5), ('F05新品钉位', PIN_F05, 1, 2),
                                    ('F07大促尖货固定坑', PIN_F07, 4, 6)]:
    for i, (code, name, ser, size, price, daily, stock, days) in enumerate(pins, 1):
        pin_rows.append((group, i, code, name, SERIES[ser]['name'], size, f'{price:.0f}元',
                         f'{daily}件/日', f'{stock}件', f'{days}天',
                         '移动端取前%d个' % take_m if i <= take_m else '仅PC端展示'))
fill_sheet(ws, '固定坑位SKU名单（移动端取前N个，PC端全量）',
           ['所属模块', '坑位序', 'SKU编码', '商品名', '系列', '尺码段', '售价', '日均动销', '可售库存', '上架天数', '端展示规则'],
           pin_rows, [16, 8, 16, 34, 10, 8, 8, 10, 9, 9, 18])
ws = wb.create_sheet('新品池')
new_pin_codes = {p[0] for p in PIN_F05}
rows = [(code, name, SERIES[ser]['name'], size, f'{price:.0f}元', f'{daily}件/日', f'{stock}件', f'{days}天',
         '钉位' if code in new_pin_codes else '算法候选')
        for code, name, ser, size, price, daily, stock, days in NEW_POOL]
fill_sheet(ws, f'新品池（上架≤30天，{len(NEW_POOL)} SKU）',
           ['SKU编码', '商品名', '系列', '尺码段', '售价', '日均动销', '可售库存', '上架天数', '坑位角色'], rows,
           [16, 36, 10, 8, 8, 10, 9, 9, 10])
ws = wb.create_sheet('大促尖货池')
rows = [(code, name, SERIES[ser]['name'], size, f'{price:.0f}元', f'{daily}件/日', f'{stock}件', f'{days}天',
         '固定坑' if code in [p[0] for p in PIN_F07] else '算法候选')
        for code, name, ser, size, price, daily, stock, days in PROMO_POOL]
fill_sheet(ws, f'大促尖货池（{len(PROMO_POOL)} SKU，五一大促标签）',
           ['SKU编码', '商品名', '系列', '尺码段', '售价', '日均动销', '可售库存', '上架天数', '坑位角色'], rows,
           [16, 38, 10, 8, 8, 10, 9, 9, 10])
ws = wb.create_sheet('广告位商品池')
rows = [(code, name, SERIES[ser]['name'], size, f'{price:.0f}元', f'{daily}件/日', f'{stock}件', f'{days}天')
        for code, name, ser, size, price, daily, stock, days in AD_POOL]
fill_sheet(ws, f'广告位商品池（自营{len(AD_POOL)} SKU，信息流广告位CPC计费）',
           ['SKU编码', '商品名', '系列', '尺码段', '售价', '日均动销', '可售库存', '上架天数'], rows,
           [16, 38, 10, 8, 8, 10, 9, 9])
ws = wb.create_sheet('坑位需求与池余量')
kv_sheet(ws, '坑位需求 vs 商品池余量勾稽', [
    ('模块坑位需求', f"移动端合计{SLOTS_TOTAL['M']}坑（自然{NATURAL_SLOTS['M']}+广告{AD_SLOTS['M']}）；PC端合计{SLOTS_TOTAL['P']}坑（自然{NATURAL_SLOTS['P']}+广告{AD_SLOTS['P']}）"),
    ('去重后最大需求', '会话级D1去重后同一页面最大唯一SKU需求=PC端90个（自然85+广告5）'),
    ('自营池余量', f'自营在售{POOL_TOTAL_SKU} SKU - PC端需求{SLOTS_TOTAL["P"]} = {POOL_TOTAL_SKU - SLOTS_TOTAL["P"]} SKU余量（{pct1(POOL_TOTAL_SKU - SLOTS_TOTAL["P"], POOL_TOTAL_SKU)}%）'),
    ('新品池余量', f'新品池{len(NEW_POOL)} SKU - F05算法+钉位需求{MODULES["F05"]["alg"]["P"] + MODULES["F05"]["fixed"]["P"]}(PC) = {len(NEW_POOL) - MODULES["F05"]["alg"]["P"] - MODULES["F05"]["fixed"]["P"]} SKU余量'),
    ('大促池余量', f'大促池{len(PROMO_POOL)} SKU - F07固定+算法需求{MODULES["F07"]["alg"]["P"] + MODULES["F07"]["fixed"]["P"]}(PC) = {len(PROMO_POOL) - MODULES["F07"]["alg"]["P"] - MODULES["F07"]["fixed"]["P"]} SKU余量'),
    ('广告池余量', f'广告池{len(AD_POOL)} SKU - PC广告坑位{AD_SLOTS["P"]} = {len(AD_POOL) - AD_SLOTS["P"]} SKU余量；频控D3下24h单SKU≤2次曝光'),
    ('填充顺序', '固定坑位→广告坑位（仅F06）→算法坑位；任一环节候选不足按算法兜底规则顺延'),
])
save(wb, ATT, '附件02_商品池与坑位底账.xlsx')

# ============ 附件03 推荐算法与召回规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '算法定义'
rows = [(a['id'], a['name'], a['mod'], a['recall'], a['pool'], a['filter_'], a['rank'], a['fallback'],
         f"移动{a['need']['M']}/PC{a['need']['P']}") for a in ALGORITHMS]
fill_sheet(ws, '推荐算法分层定义（4套算法按模块分工）',
           ['算法ID', '算法名', '适用模块', '召回逻辑', '候选池', '过滤规则', '排序公式', '兜底策略', '算法坑位需求'],
           rows, [9, 12, 8, 40, 34, 34, 44, 32, 12])
ws = wb.create_sheet('填充优先级')
kv_sheet(ws, '坑位填充优先级与校验链', [
    ('填充顺序', '①固定坑位（运营钉位名单，校验在池+有货）→②广告坑位（仅F06，广告池Top）→③算法坑位（模块专属算法）'),
    ('固定坑校验', '钉位SKU必须在自营池、有货（库存≥1）、未被其他模块占用；移动端F04/F07各取前3/4个钉位'),
    ('广告坑校验', '从广告池24 SKU按相关性×eCPM取Top；过D2互斥/D3频控/D5同屏≤1/D6库存'),
    ('算法坑校验', '召回→过滤（D1/D4/D5/D6）→排序→填充；不足按兜底规则顺延'),
    ('会话级去重', 'D1保证同一SKU全页仅1次；跨模块填充时先占用者优先（固定>广告>算法）'),
    ('降级出口', '算法服务超时/候选池不足→该模块按兜底规则回填，不阻塞整页渲染'),
])
ws = wb.create_sheet('候选池规模')
kv_sheet(ws, '各算法候选池规模与需求勾稽', [
    ('ALG-01热销榜', f"候选=自营{POOL_TOTAL_SKU} SKU剔除库存<3件；需求=F04算法坑移动9/PC15，余量充足"),
    ('ALG-02新品', f"候选=新品池{len(NEW_POOL)} SKU；需求=F05算法坑移动5/PC8+钉位1/2，余量{len(NEW_POOL) - MODULES['F05']['alg']['P'] - MODULES['F05']['fixed']['P']} SKU"),
    ('ALG-03个性化', f"候选=自营{POOL_TOTAL_SKU} SKU∩行为相似用户偏好；需求=F06自然坑移动27/PC45，冷启动走热销榜兜底"),
    ('ALG-04大促聚合', f"候选=大促池{len(PROMO_POOL)} SKU；需求=F07算法坑移动2/PC4+固定4/6，余量{len(PROMO_POOL) - MODULES['F07']['alg']['P'] - MODULES['F07']['fixed']['P']} SKU"),
    ('全页唯一SKU', f"PC端最大需求90个 < 自营池{POOL_TOTAL_SKU}个，去重后余量{POOL_TOTAL_SKU - SLOTS_TOTAL['P']}个"),
])
save(wb, ATT, '附件03_推荐算法与召回规则.xlsx')

# ============ 附件04 广告混排与曝光去重规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '混排规则'
rows = [(k, v) for k, v in AD_RULES.items()]
fill_sheet(ws, f'{BRAND} · 附件04 {CATEGORY}页F06广告混排规则（N9+A1块结构）',
           ['规则项', '规则内容'], rows, [14, 120])
ws = wb.create_sheet('广告位与计费')
kv_sheet(ws, '广告位商品池与计费口径', [
    ('广告池', f'自营广告位商品{len(AD_POOL)} SKU（信息流广告位，覆盖CS/DR/WY/HW四系列）'),
    ('计费方式', f'CPC按点击计费{AD_CPC}元/点击；日预算上限{fmt_int(AD_DAILY_BUDGET)}元'),
    ('日点击上限', f'预算÷CPC={fmt_int(AD_DAILY_BUDGET)}/{AD_CPC}={AD_DAILY_CLICK_CAP:,}次/日'),
    ('方案预估日点击', f'广告坑位月点击{fmt_int(AD_CLK)}÷30={AD_DAILY_CLK:,.0f}次/日≤{AD_DAILY_CLICK_CAP:,}次/日（预算内）'),
    ('预算利用率', f'{pct1(AD_DAILY_CLK, AD_DAILY_CLICK_CAP)}%（预留{pct1(AD_DAILY_CLICK_CAP - AD_DAILY_CLK, AD_DAILY_CLICK_CAP)}%缓冲应对大促流量上浮）'),
    ('广告标识', '「广告」角标+广告主信息；与自然商品视觉区分但不遮挡价格/销量'),
])
ws = wb.create_sheet('CTR与价值假设')
kv_sheet(ws, '点击率假设与广告价值勾稽', [
    ('自然CTR基线', 'F06自然商品CTR=4.6%（近30天品类页推荐模块基线）'),
    ('广告CTR假设', '广告位CTR=6.0%（定向+素材优化预期；验收阈值=广告CTR≥自然CTR×105%）'),
    ('广告月曝光', f'{fmt_int(AD_IMP)}次（移动+PC合计，按N9+A1块结构从加载坑位折算）'),
    ('广告月点击', f'{fmt_int(AD_CLK)}次；广告月成交{fmt_int(AD_PAID)}单；广告月GMV={fmt_int(AD_GMV)}元'),
    ('机会成本', f'同等{fmt_int(AD_IMP)}次曝光若按自然商品漏斗折算预期GMV={fmt_int(OPP_GMV)}元'),
    ('广告产出倍数', f'广告坑位GMV/自然口径机会成本={AD_VS_ORG:.3f}（广告位产出高于自然{pct1(AD_GMV - OPP_GMV, OPP_GMV)}%，混排成立前提）'),
    ('大促校验', '若大促期流量上浮导致预估日点击>10,434次，按预算优先级降频：先压自然坑位加载深度，再降广告频控'),
])
ws = wb.create_sheet('曝光去重约束')
rows = [(d[0], d[1], d[2]) for d in DEDUP]
fill_sheet(ws, '曝光去重与频控约束（D1~D6）', ['约束ID', '约束名', '规则内容'], rows, [8, 16, 120])
ws = wb.create_sheet('验收校验点')
kv_sheet(ws, '去重约束验收校验点', [
    ('C1', '抽样100个会话日志：同一SKU跨模块重复曝光数=0'),
    ('C2', '广告位SKU在自然坑位重复出现数=0'),
    ('C3', '同一用户24h内同一广告SKU曝光>2次的记录=0'),
    ('C4', '已加购/已购SKU出现在算法坑位的记录=0（固定钉位除外且带「已购」角标）'),
    ('C5', '任一屏广告坑位>1或同系列>3坑的渲染记录=0'),
    ('C6', '库存<3件SKU进入算法填充的记录=0；固定坑位库存=0时下架告警触发'),
])
save(wb, ATT, '附件04_广告混排与曝光去重规则.xlsx')

# ============ 附件05 转化基线与验收指标 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '模块漏斗基线'
rows = []
for r in FUNNEL_ROWS:
    mod_name = MODULES[r['mod']]['name']
    dev_name = TRAFFIC[r['dev']]['name']
    rows.append((r['mod'], mod_name, r['sub'], dev_name, fmt_int(r['imp']),
                 f"{r['reach'] * 100:.0f}%/{r['loaded_slots']:.1f}坑", f"{r['clk'] / r['imp'] * 100:.2f}%",
                 fmt_int(r['clk']), f"{r['cart'] / r['clk'] * 100:.1f}%", fmt_int(r['cart']),
                 f"{r['order'] / r['cart'] * 100:.1f}%", fmt_int(r['order']),
                 f"{r['paid'] / r['order'] * 100:.1f}%", fmt_int(r['paid']), f"{r['gmv']:,.0f}元"))
fill_sheet(ws, f'模块级转化漏斗基线（{BASE_WINDOW}，移动+PC分列）',
           ['模块', '模块名', '坑位类型', '端', '商品曝光', '到达率/加载坑位', 'CTR', '点击',
            '点击→加购', '加购', '加购→下单', '下单', '下单→支付', '支付订单', '预估GMV'],
           rows, [7, 12, 9, 10, 13, 14, 8, 11, 10, 10, 10, 10, 10, 11, 12])
ws = wb.create_sheet('汇总漏斗')
rows = []
for mid in MODULES:
    a = MOD_FUNNEL[mid]
    rows.append((mid, MODULES[mid]['name'], fmt_int(a['imp']), f"{a['ctr'] * 100:.2f}%", fmt_int(a['clk']),
                 f"{a['cart_rate'] * 100:.1f}%", fmt_int(a['cart']), f"{a['order_rate'] * 100:.1f}%",
                 fmt_int(a['order']), f"{a['pay_rate'] * 100:.1f}%", fmt_int(a['paid']), f"{a['gmv']:,.0f}元",
                 f"{pct1(a['gmv'], TOTAL_FUNNEL['gmv'])}%"))
rows.append(('合计', '商品模块', fmt_int(TOTAL_FUNNEL['imp']), f"{TOTAL_FUNNEL['ctr'] * 100:.2f}%",
             fmt_int(TOTAL_FUNNEL['clk']), f"{TOTAL_FUNNEL['cart_rate'] * 100:.1f}%",
             fmt_int(TOTAL_FUNNEL['cart']), f"{TOTAL_FUNNEL['order_rate'] * 100:.1f}%",
             fmt_int(TOTAL_FUNNEL['order']), f"{TOTAL_FUNNEL['pay_rate'] * 100:.1f}%",
             fmt_int(TOTAL_FUNNEL['paid']), f"{TOTAL_FUNNEL['gmv']:,.0f}元", '100.0%'))
fill_sheet(ws, '模块汇总漏斗与GMV贡献',
           ['模块', '模块名', '商品曝光', 'CTR', '点击', '点击→加购', '加购', '加购→下单', '下单',
            '下单→支付', '支付订单', '预估GMV', 'GMV占比'], rows,
           [7, 12, 13, 8, 11, 11, 10, 10, 10, 10, 11, 13, 9])
ws = wb.create_sheet('类目动销勾稽')
kv_sheet(ws, '模块归因 vs 类目动销勾稽', [
    ('池日均动销', f'{fmt_int(POOL_DAILY_UNITS)}件/日（自营{POOL_TOTAL_SKU} SKU合计）'),
    ('月动销件数', f'{fmt_int(POOL_DAILY_UNITS)}×30={fmt_int(MONTHLY_UNITS)}件'),
    ('月订单口径', f'{fmt_int(MONTHLY_UNITS)}件÷{UNITS_PER_ORDER}件/单={CATEGORY_ORDERS:,.0f}单'),
    ('模块归因支付订单', f'{fmt_int(TOTAL_FUNNEL["paid"])}单（漏斗支付级）'),
    ('归因覆盖率', f'{pct1(TOTAL_FUNNEL["paid"], CATEGORY_ORDERS)}%——商品模块归因覆盖绝大部分动销订单，其余来自搜索直达/活动专题等非模块入口'),
    ('加权客单', f'模块归因GMV/支付订单={TOTAL_AOV:.1f}元/单；池加权均价{POOL_AVG_PRICE:.0f}元/件'),
])
ws = wb.create_sheet('验收KPI')
fill_sheet(ws, '上线后验收KPI与预警阈值',
           ['KPI', '口径', '上线后7天目标', '上线后30天目标', '预警/降级触发'],
           [('KPI-01模块CTR达成', '各模块CTR/同模块基线CTR', '≥基线×1.00', '≥基线×1.05', '任一模块连续3天<基线×0.95→排查坑位与素材'),
            ('KPI-02广告CTR达标', 'F06广告位CTR/自然商品CTR', '≥自然×1.05', '≥自然×1.10', '广告CTR<自然CTR→暂停该广告SKU并换补'),
            ('KPI-03广告预算执行', '日广告消耗/日预算12,000元', '≤100%', '≤100%', '预估日点击>10,434次→先降加载深度再降频控'),
            ('KPI-04去重零违规', 'D1~D6校验点C1~C6', '=0违规', '=0违规', '任一>0→当天修复并复盘'),
            ('KPI-05坑位填充率', '算法坑位实际填充SKU数/配置坑位数', '≥95%', '≥98%', '<90%→检查候选池与库存校验'),
            ('KPI-06模块GMV占比', '商品模块归因GMV/品类页总GMV', '≥90%', '≥93%', '<85%→复核归因口径与漏斗'),
            ('KPI-07移动端性能', '品类页首屏可交互时间', '≤1.5s', '≤1.5s', '>2.0s→裁剪非首屏楼层')],
           [16, 34, 14, 14, 52])
save(wb, ATT, '附件05_转化基线与验收指标.xlsx')

# ============ 交付物：商品模块编排方案 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '编排方案总览'
kv_sheet(ws, f'{BRAND} · {CATEGORY}品类页商品模块编排方案（{EFFECTIVE_DATE}生效）', [
    ('方案目标', f'对{PAGE}4个商品模块（F04热销榜/F05新品/F06猜你喜欢/F07大促尖货）完成坑位规则、推荐算法、广告混排与曝光去重编排，{PROMO_WINDOW}大促期执行'),
    ('楼层结构', f'全页{len(FLOORS)}个楼层，其中商品模块4个承担SKU坑位；每层均有转化目标与移动端优先约束'),
    ('坑位规模', f"移动端{SLOTS_TOTAL['M']}坑（自然{NATURAL_SLOTS['M']}+广告{AD_SLOTS['M']}，全页广告占比{pct1(AD_SLOTS['M'], SLOTS_TOTAL['M'])}%）；PC端{SLOTS_TOTAL['P']}坑（自然{NATURAL_SLOTS['P']}+广告{AD_SLOTS['P']}，全页广告占比{pct1(AD_SLOTS['P'], SLOTS_TOTAL['P'])}%）；F06模块内广告占比=10.0%"),
    ('商品池', f'自营在售{POOL_TOTAL_SKU} SKU（日均动销{fmt_int(POOL_DAILY_UNITS)}件）；广告位商品{len(AD_POOL)} SKU；新品池{len(NEW_POOL)}、大促池{len(PROMO_POOL)}'),
    ('算法分层', 'ALG-01热销榜分/ALG-02新品分/ALG-03个性化分/ALG-04大促聚合分，按模块分工+兜底链'),
    ('广告混排', f'F06采用N9+A1块结构：移动广告坑位{{10,20,30}}、PC{{10,20,30,40,50}}；日预算{fmt_int(AD_DAILY_BUDGET)}元/CPC{AD_CPC}元，预估日点击{AD_DAILY_CLK:,.0f}次在预算内'),
    ('去重约束', 'D1会话去重/D2广告互斥/D3频控/D4已购排除/D5同屏多样性/D6库存校验'),
    ('基线预估', f"月商品曝光{fmt_int(TOTAL_FUNNEL['imp'])}次→点击{fmt_int(TOTAL_FUNNEL['clk'])}→加购{fmt_int(TOTAL_FUNNEL['cart'])}→下单{fmt_int(TOTAL_FUNNEL['order'])}→支付{fmt_int(TOTAL_FUNNEL['paid'])}单→GMV{fmt_int(TOTAL_FUNNEL['gmv'])}元；模块归因覆盖类目动销订单{pct1(TOTAL_FUNNEL['paid'], CATEGORY_ORDERS)}%"),
])
ws = wb.create_sheet('页面楼层与模块清单')
fill_sheet(ws, '页面楼层清单与每层转化目标（移动端优先）',
           ['楼层ID', '楼层/模块名', '类型', '移动端呈现', 'PC端呈现', '转化目标', '移动端优先约束'],
           [(f[0], f[1], f[2], f[3], f[4], f[5], f[6]) for f in FLOORS], [8, 18, 12, 22, 18, 40, 52])
ws = wb.create_sheet('商品池与坑位分配')
PIN_BY_MOD = {'F04': PIN_F04, 'F05': PIN_F05, 'F07': PIN_F07}
rows = []
for mid in PRODUCT_MODULES:
    m = MODULES[mid]
    pins = PIN_BY_MOD.get(mid, [])
    for d in ('M', 'P'):
        pin_txt = ('钉位:' + '、'.join(p[0] for p in pins[:m['fixed'][d]])) if m['fixed'][d] else '无固定坑'
        rows.append((mid, m['name'], TRAFFIC[d]['name'], m['slots'][d], m['fixed'][d], m['alg'][d], m['ad'][d],
                     pin_txt))
fill_sheet(ws, '商品模块坑位分配（固定/算法/广告拆分）',
           ['模块', '模块名', '端', '总坑位', '固定坑位', '算法坑位', '广告坑位', '固定坑SKU'], rows,
           [7, 12, 10, 9, 10, 10, 9, 60])
ws = wb.create_sheet('推荐算法与召回规则')
rows = [(a['id'], a['name'], a['mod'], a['recall'], a['pool'], a['rank'], a['fallback'],
         f"移动{a['need']['M']}/PC{a['need']['P']}") for a in ALGORITHMS]
fill_sheet(ws, '推荐算法分层（召回/候选池/排序/兜底）',
           ['算法ID', '算法名', '模块', '召回逻辑', '候选池', '排序公式', '兜底策略', '坑位需求'], rows,
           [9, 12, 7, 44, 36, 48, 34, 10])
ws = wb.create_sheet('广告混排规则')
rows = [(k, v) for k, v in AD_RULES.items()]
fill_sheet(ws, 'F06广告混排规则（N9+A1块结构）', ['规则项', '规则内容'], rows, [14, 120])
ws = wb.create_sheet('曝光去重与频控')
CHECKS = ['同一SKU跨模块重复曝光=0', '广告SKU自然坑位重复=0', '同一用户24h同一广告SKU曝光>2次=0',
          '已购SKU入算法坑位=0（固定钉位带「已购」角标除外）', '单屏广告>1或同系列>3坑=0', '库存<3件入算法填充=0']
fill_sheet(ws, '曝光去重约束D1~D6与验收校验点', ['约束ID', '约束名', '规则内容', '验收校验点'],
           [(d[0], d[1], d[2], f'C{i + 1}：{CHECKS[i]}') for i, d in enumerate(DEDUP)],
           [8, 16, 96, 44])
ws = wb.create_sheet('转化漏斗预估')
rows = []
for r in FUNNEL_ROWS:
    rows.append((r['mod'], MODULES[r['mod']]['name'], r['sub'], TRAFFIC[r['dev']]['name'],
                 fmt_int(r['imp']), f"{r['clk'] / r['imp'] * 100:.2f}%", fmt_int(r['clk']),
                 fmt_int(r['cart']), fmt_int(r['order']), fmt_int(r['paid']), f"{r['gmv']:,.0f}元"))
rows.append(('合计', '商品模块', '自然+广告', '移动+PC', fmt_int(TOTAL_FUNNEL['imp']),
             f"{TOTAL_FUNNEL['ctr'] * 100:.2f}%", fmt_int(TOTAL_FUNNEL['clk']), fmt_int(TOTAL_FUNNEL['cart']),
             fmt_int(TOTAL_FUNNEL['order']), fmt_int(TOTAL_FUNNEL['paid']), f"{TOTAL_FUNNEL['gmv']:,.0f}元"))
fill_sheet(ws, f'模块级转化漏斗预估（{BASE_WINDOW}基线口径）',
           ['模块', '模块名', '坑位类型', '端', '商品曝光', 'CTR', '点击', '加购', '下单', '支付订单', '预估GMV'],
           rows, [7, 12, 9, 10, 13, 8, 11, 10, 10, 11, 13])
ws = wb.create_sheet('广告价值与预算勾稽')
kv_sheet(ws, '广告混排价值与预算勾稽', [
    ('广告月曝光/点击', f'{fmt_int(AD_IMP)}次曝光→{fmt_int(AD_CLK)}次点击（CTR{AD_CLK / AD_IMP * 100:.2f}%）'),
    ('广告月成交', f'{fmt_int(AD_PAID)}单、GMV{fmt_int(AD_GMV)}元'),
    ('自然机会成本', f'同等曝光按自然商品漏斗预期GMV={fmt_int(OPP_GMV)}元；广告产出倍数={AD_VS_ORG:.3f}'),
    ('预算勾稽', f'预估日点击{AD_DAILY_CLK:,.0f}次×CPC{AD_CPC}元={AD_DAILY_COST:,.0f}元/日≤日预算{fmt_int(AD_DAILY_BUDGET)}元（利用率{pct1(AD_DAILY_CLK, AD_DAILY_CLICK_CAP)}%）'),
    ('降级规则', '大促流量上浮致预估日点击>10,434次时：先降F06加载深度（21.6→18坑），再收紧D3频控（24h≤1次）'),
])
ws = wb.create_sheet('异常降级与验收清单')
fill_sheet(ws, '异常降级路径与验收清单', ['场景', '降级/处理', '验收方式'],
           [('算法服务超时', '该模块按兜底规则回填（F04→30日动销窗；F06→热销榜Top；F07→回填ALG-01），不阻塞整页', '接口熔断日志+页面渲染冒烟'),
            ('候选池不足', '固定坑位顺延至算法；算法不足置「更多」入口，不留空坑', '坑位填充率KPI≥95%/98%'),
            ('广告预算打满', '当日广告点击达10,434次上限→广告位停投，自然坑位顺延补齐，次日恢复', '预算消耗监控+坑位实填核对'),
            ('库存归零', 'D6校验剔除库存<3件SKU；固定坑位库存=0下架并告警运营', '库存校验日志+告警回执'),
            ('去重违规', 'C1~C6任一>0→当天修复并复盘；连续2日违规→回滚上一版坑位配置', '会话日志抽样100条/日'),
            ('移动端性能劣化', '首屏可交互>2.0s→裁剪F08/F09非首屏楼层', '性能监控日报')],
           [16, 80, 40])
ws = wb.create_sheet('口径与数据说明')
kv_sheet(ws, '口径与数据说明', [
    ('统计窗口', BASE_WINDOW),
    ('流量口径', 'PV=页面浏览量；UV=独立访客；模块到达率=PV中该模块至少部分可见的比例'),
    ('曝光口径', '商品卡片曝光=PV×到达率×有效曝光坑位数；F06按平均加载3.6屏(移动)/4.0屏(PC)折算'),
    ('转化口径', '曝光→点击→加购→下单→支付为级间漏斗；GMV=支付订单×模块客单价'),
    ('动销勾稽', f'池日均动销{fmt_int(POOL_DAILY_UNITS)}件/日，件/单系数{UNITS_PER_ORDER}；模块归因覆盖率{pct1(TOTAL_FUNNEL["paid"], CATEGORY_ORDERS)}%'),
    ('坑位口径', '坑位=SKU卡片位；固定坑位=运营钉位；广告坑位=信息流广告位商品（CPC计费）'),
    ('去重范围', '会话级=同一用户一次访问会话；24h频控按用户ID跨会话累计'),
])
save(wb, DEL, '棉朵BloomBaby纸尿裤品类页商品模块编排方案.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('tid', '7709037543706611475'), ('brand', BRAND), ('category', CATEGORY), ('page', PAGE),
    ('effective_date', EFFECTIVE_DATE), ('promo_window', PROMO_WINDOW), ('base_window', BASE_WINDOW),
    ('traffic', OrderedDict([
        ('mobile', OrderedDict(uv=TRAFFIC['M']['uv'], pv_per_uv=TRAFFIC['M']['pv_per_uv'], pv=r2(PV['M']))),
        ('pc', OrderedDict(uv=TRAFFIC['P']['uv'], pv_per_uv=TRAFFIC['P']['pv_per_uv'], pv=r2(PV['P']))),
        ('total_uv', UV_TOTAL), ('total_pv', r2(PV_TOTAL)),
        ('mobile_pv_share_pct', pct1(PV['M'], PV_TOTAL)),
    ])),
    ('modules', OrderedDict([
        (mid, OrderedDict(name=MODULES[mid]['name'], slots=MODULES[mid]['slots'],
                          fixed=MODULES[mid]['fixed'], alg=MODULES[mid]['alg'], ad=MODULES[mid]['ad'],
                          funnel=OrderedDict((k, MOD_FUNNEL[mid][k]) for k in
                                             ['imp', 'clk', 'cart', 'order', 'paid', 'gmv',
                                              'ctr', 'cart_rate', 'order_rate', 'pay_rate'])))
        for mid in MODULES
    ])),
    ('slot_totals', OrderedDict([
        ('mobile', OrderedDict(total=SLOTS_TOTAL['M'], natural=NATURAL_SLOTS['M'], ad=AD_SLOTS['M'],
                               page_ad_share_pct=pct1(AD_SLOTS['M'], SLOTS_TOTAL['M']),
                               f06_ad_share_pct=pct1(MODULES['F06']['ad']['M'], MODULES['F06']['slots']['M']))),
        ('pc', OrderedDict(total=SLOTS_TOTAL['P'], natural=NATURAL_SLOTS['P'], ad=AD_SLOTS['P'],
                           page_ad_share_pct=pct1(AD_SLOTS['P'], SLOTS_TOTAL['P']),
                           f06_ad_share_pct=pct1(MODULES['F06']['ad']['P'], MODULES['F06']['slots']['P']))),
    ])),
    ('pool', OrderedDict([
        ('self_sku', POOL_TOTAL_SKU), ('daily_units', POOL_DAILY_UNITS), ('stock_units', POOL_STOCK_UNITS),
        ('avg_price_yuan', POOL_AVG_PRICE), ('new_pool', len(NEW_POOL)), ('promo_pool', len(PROMO_POOL)),
        ('ad_pool', len(AD_POOL)), ('pin_skus', len(ALL_PINS)),
        ('series', OrderedDict((s[0], OrderedDict(sku=s[2], daily_units=s[3], stock=s[4], avg_price=s[5]))
                               for s in POOL_SERIES)),
        ('size_dist', dict(SIZE_DIST)), ('band_dist', dict(BAND_DIST)),
        ('max_unique_demand_pc', SLOTS_TOTAL['P']), ('pool_headroom', POOL_TOTAL_SKU - SLOTS_TOTAL['P']),
    ])),
    ('ad_mix', OrderedDict([
        ('rule', 'N9+A1块结构；每第10坑为广告位'),
        ('ad_positions', OrderedDict(mobile=[10, 20, 30], pc=[10, 20, 30, 40, 50])),
        ('ad_pool_size', len(AD_POOL)), ('cpc_yuan', AD_CPC), ('daily_budget_yuan', AD_DAILY_BUDGET),
        ('daily_click_cap', AD_DAILY_CLICK_CAP),
        ('monthly_impressions', iround(AD_IMP)), ('monthly_clicks', iround(AD_CLK)),
        ('monthly_paid_orders', iround(AD_PAID)), ('monthly_gmv_yuan', r2(AD_GMV)),
        ('daily_clicks_est', round(AD_DAILY_CLK, 1)), ('daily_cost_est_yuan', r2(AD_DAILY_COST)),
        ('budget_utilization_pct', pct1(AD_DAILY_CLK, AD_DAILY_CLICK_CAP)),
        ('organic_opportunity_gmv_yuan', r2(OPP_GMV)), ('ad_vs_organic_ratio', round(AD_VS_ORG, 3)),
    ])),
    ('dedup', OrderedDict([(d[0], d[1]) for d in DEDUP])),
    ('funnel_total', OrderedDict([
        ('imp', iround(TOTAL_FUNNEL['imp'])), ('clk', iround(TOTAL_FUNNEL['clk'])),
        ('cart', iround(TOTAL_FUNNEL['cart'])), ('order', iround(TOTAL_FUNNEL['order'])),
        ('paid', iround(TOTAL_FUNNEL['paid'])), ('gmv_yuan', r2(TOTAL_FUNNEL['gmv'])),
        ('ctr_pct', round(TOTAL_FUNNEL['ctr'] * 100, 2)),
        ('cart_rate_pct', round(TOTAL_FUNNEL['cart_rate'] * 100, 1)),
        ('order_rate_pct', round(TOTAL_FUNNEL['order_rate'] * 100, 1)),
        ('pay_rate_pct', round(TOTAL_FUNNEL['pay_rate'] * 100, 1)),
        ('avg_order_value_yuan', round(TOTAL_AOV, 1)),
    ])),
    ('category_recon', OrderedDict([
        ('monthly_units', MONTHLY_UNITS), ('units_per_order', UNITS_PER_ORDER),
        ('category_orders', iround(CATEGORY_ORDERS)),
        ('module_paid_orders', iround(TOTAL_FUNNEL['paid'])),
        ('coverage_pct', pct1(TOTAL_FUNNEL['paid'], CATEGORY_ORDERS)),
    ])),
    ('funnel_rows', [OrderedDict(
        mod=r['mod'], sub=r['sub'], dev=r['dev'], imp=iround(r['imp']), clk=iround(r['clk']),
        cart=iround(r['cart']), order=iround(r['order']), paid=iround(r['paid']),
        gmv_yuan=r2(r['gmv'])) for r in FUNNEL_ROWS]),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; total funnel',
      {k: stats['funnel_total'][k] for k in ('imp', 'clk', 'paid', 'gmv_yuan')},
      'coverage', stats['category_recon']['coverage_pct'], '%')
