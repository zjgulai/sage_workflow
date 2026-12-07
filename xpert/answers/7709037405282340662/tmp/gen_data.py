#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037405282340662 定义店铺页面结构（P2 meta_hit=false）
# 场景：棉朵BloomBaby「恒温学饮杯Pro」新品首发落地页结构定义（8楼层+7营销组件+6SKU+漏斗+预算勾稽）；关键数字均机械重算。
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
PRODUCT = '恒温学饮杯Pro'
PAGE_NAME = f'{PRODUCT}新品首发页'
LAUNCH_DATE = '2026-03-20'
SALE_END = '2026-03-26'
ONLINE_AT = '2026-03-19 20:00'
FREEZE_DATE = '2026-03-17'
PAGE_BUDGET = 160000.0

# ============ SKU 矩阵（2容量×3颜色=6 SKU） ============
# 字段：SKU号/容量/颜色/首发价/划线价/采购成本/履约成本/首发库存/销量占比
COLORS = ['樱花粉', '天空蓝', '薄荷绿']
COLOR_CODE = {'樱花粉': 'PK', '天空蓝': 'BL', '薄荷绿': 'GN'}
SPECS = [(350, 159.0, 219.0, 68.0), (450, 189.0, 259.0, 82.0)]
STOCK_PER_SKU = 1300
UNIT_COST_FULFILL = 9.5
SALES_SHARE = [0.22, 0.20, 0.16, 0.16, 0.14, 0.12]
SKUS = []
for cap, price, list_price, cost in SPECS:
    for color in COLORS:
        SKUS.append(OrderedDict([
            ('sku', f'DR-{cap}-{COLOR_CODE[color]}'),
            ('capacity', cap), ('color', color), ('price', price), ('list_price', list_price),
            ('cost', cost), ('fulfill', UNIT_COST_FULFILL), ('stock', STOCK_PER_SKU),
        ]))
# 销量占比按 SKU 顺序（350三色 22/20/16，450三色 16/14/12）
for sku, share in zip(SKUS, SALES_SHARE):
    sku['share'] = share

TOTAL_STOCK = sum(s['stock'] for s in SKUS)
PRICE_350 = SPECS[0][1]
PRICE_450 = SPECS[1][1]
MIX_350 = sum(s['share'] for s in SKUS if s['capacity'] == 350)
MIX_450 = sum(s['share'] for s in SKUS if s['capacity'] == 450)
AOV = MIX_350 * PRICE_350 + MIX_450 * PRICE_450
MARGIN_350 = PRICE_350 - SPECS[0][3] - UNIT_COST_FULFILL
MARGIN_450 = PRICE_450 - SPECS[1][3] - UNIT_COST_FULFILL
MARGIN_W = MIX_350 * MARGIN_350 + MIX_450 * MARGIN_450

# ============ 流量结构（附件05） ============
# 字段：渠道/UV/移动端占比
CHANNELS = [
    ('App首页Banner位', 180000, 1.00),
    ('小程序/公众号菜单', 72000, 1.00),
    ('私域社群（企微/社群接龙）', 48000, 0.95),
    ('线下门店扫码/体验店物料', 30000, 0.90),
    ('搜索/自然流量', 30000, 0.46),
]
TOTAL_UV = sum(c[1] for c in CHANNELS)
MOBILE_UV = sum(int(round(c[1] * c[2])) for c in CHANNELS)
MOBILE_SHARE = MOBILE_UV / TOTAL_UV

# ============ 转化漏斗假设（附件05基准内） ============
R_CTR = 0.080      # UV→首屏CTA点击
R_CART = 0.40      # 点击→加购
R_ORDER = 0.50     # 加购→下单
R_PAY = 0.92       # 下单→支付
UNITS_PER_ORDER = 1.04

CLICK = int(round(TOTAL_UV * R_CTR))
CART = int(round(CLICK * R_CART))
ORDER = int(round(CART * R_ORDER))
PAID = int(round(ORDER * R_PAY))
UNITS = int(round(PAID * UNITS_PER_ORDER))
PER_SKU_UNITS = [int(round(UNITS * s['share'])) for s in SKUS]
GMV = PAID * AOV
MARGIN_TOTAL = UNITS * MARGIN_W
TIGHTEST_SKU = max(zip(PER_SKU_UNITS, SKUS), key=lambda x: x[0] / x[1]['stock'])
TIGHTEST_SLACK = TIGHTEST_SKU[1]['stock'] - TIGHTEST_SKU[0]

# ============ 营销组件（附件03） ============
# 字段：ID/类型/展示位置/展示规则/频控/指标名/比率假设/成本口径/成本
COUPON_FACE = 10.0      # 首单券面值（元/张）
COUPON_QTY = 3200       # 首单券名额（张，先到先得）
GIFT_UNIT_COST = 9.0    # 赠品单位成本（元/份）
GIFT_QTY = 2000         # 赠品名额（份，前2,000笔支付订单）
COUPON_COST = COUPON_FACE * COUPON_QTY      # 32,000 按全额核销预留
GIFT_COST = GIFT_UNIT_COST * GIFT_QTY       # 18,000
COMPONENTS = [
    ('CMP-01', '首发价标签（价格徽章型）', 'F01首屏+F06 SKU卡常驻',
     '首发价¥159/¥189+划线价¥219/¥259+「首发立省」角标；点击定位至F06 SKU选购区',
     '常驻展示', '点击率', 0.105, '无直接成本', 0.0),
    ('CMP-02', '首单立减券浮层（券型）', 'F07+全站浮层',
     f'面值¥{COUPON_FACE:.0f}、名额{COUPON_QTY:,}张先到先得、仅限首发SKU单笔订单；领取率假设8.0%（意向{int(round(TOTAL_UV * 0.08)):,}张，名额封顶）',
     '每会话≤1次、24h≤2次、关闭后72h内不再弹', '领取率', 0.080,
     f'¥{COUPON_FACE:.0f}/张×{COUPON_QTY:,}张按全额核销预留', COUPON_COST),
    ('CMP-03', '首发赠品横幅（赠品型）', 'F07 SKU选购区上方',
     f'前{GIFT_QTY:,}笔支付订单赠「恒温杯套+30ml试用装」，支付成功页与包裹卡同步展示',
     '名额制发完即止', '点击率', 0.060, f'¥{GIFT_UNIT_COST:.0f}/份×{GIFT_QTY:,}份', GIFT_COST),
    ('CMP-04', '开售倒计时条（倒计时型）', 'F01首屏+吸底栏',
     '双阶段：距首发开售（2026-03-20 10:00）与距首发结束（2026-03-26 24:00），每日0点刷新',
     '常驻展示', '点击率', 0.035, '无直接成本', 0.0),
    ('CMP-05', '种子评价墙（口碑型）', 'F05信任背书',
     '预置20条评价均分4.8、带图6条、仅展示≥4星；真实评价上线后自然替换',
     '常驻展示', '点击率', 0.050, '无直接成本', 0.0),
    ('CMP-06', '规格对比表（信息型）', 'F04规格参数',
     '与同价位竞品对比恒温时长/材质/容量3项参数，静态展开',
     '常驻展示', '点击率', 0.020, '无直接成本', 0.0),
    ('CMP-07', '客服咨询悬浮球（服务型）', '全局右下角',
     '常驻悬浮，离底部吸底栏≥8px；点击唤起在线客服并预填「恒温学饮杯Pro首发咨询」',
     '常驻展示', '点击率', 0.018, '无直接成本', 0.0),
]
COMP_COST = sum(c[8] for c in COMPONENTS)

# ============ 预算分项（附件01） ============
# 字段：分项/金额/用途
BUDGET = [
    ('内容素材制作', 45000.0, '主视觉KV拍摄/卖点短视频/详情页设计/切图与动效'),
    ('广告投放', 40000.0, 'App首页Banner/信息流/社群种草投放'),
    ('营销组件激励', 50000.0, f'首单券面值补贴{COUPON_COST:,.0f}+首发赠品{GIFT_COST:,.0f}'),
    ('技术与监控', 15000.0, '埋点/AB实验/性能监控与数据看板'),
    ('机动备用金', 10000.0, '突发素材返工/库存追加/客服话术调整'),
]
BUDGET_TOTAL = sum(b[1] for b in BUDGET)

# ============ 楼层定义（附件02/交付物） ============
# 字段：楼层ID/名称/排序/核心模块/承载组件/转化目标指标/验收值/设计假设/移动端约束/验收方式
FLOORS = [
    ('F01', '首屏Hero', 1, '9:16竖版主视觉KV+首发价标签+「立即抢购」CTA+开售倒计时条',
     'CMP-01、CMP-04', '首屏CTA点击率', '≥7.5%', '8.0%',
     '首屏一屏完成（卖点+价格+CTA）；LCP≤2.5s；主视觉≤500KB；图片懒加载', '埋点点击率+性能监控'),
    ('F02', '核心卖点', 2, '4张卖点卡横滑：恒温/防摔/Tritan材质/350-450ml双容量',
     '—', '卖点卡点击率', '≥5.0%', '6.0%',
     '横滑卡片≤4个；单卡图≤300KB；触控热区≥44px', '埋点点击率'),
    ('F03', '场景短视频', 3, '≤15s静音自动播放使用场景（奶瓶清洗/户外/夜间保温）',
     '—', '视频播放率/完播率', '≥70%/≥30%', '75%/35%',
     '默认静音自动播放带字幕；Wi-Fi/4G自适应码率；不自动出声', '播放器埋点'),
    ('F04', '规格参数', 4, '折叠参数表（材质/容量/尺寸/重量/认证）+规格对比表',
     'CMP-06', '参数区展开率', '≥12%', '15%',
     '默认折叠收起；展开不超过3屏；对比表横滑≤1次', '展开事件埋点'),
    ('F05', '信任背书', 5, '3项认证徽章+检测报告入口+20条种子评价墙',
     'CMP-05', '背书区点击率', '≥4.0%', '5.0%',
     '证书图片可点开大图；评价卡片≤3行截断；徽章可点击', '埋点点击率'),
    ('F06', 'SKU选购', 6, '容量×颜色选择器+数量步进+详情锚点+吸底购买栏',
     '—', '点击→加购率/SKU切换率', '≥35%/≥20%', '40%/25%',
     '选择器吸底常驻；按钮热区≥44px；选中态高亮；已售罄SKU置灰', '加购/切换埋点'),
    ('F07', '首发权益', 7, '首单立减券领取入口+赠品说明+开售倒计时',
     'CMP-02、CMP-03', '券领取率', '≥6.0%', '8.0%（名额3,200封顶）',
     '弹层距底部CTA≥16px不遮挡；关闭后72h内不再弹', '领取/曝光埋点'),
    ('F08', 'FAQ与售后', 8, '6条手风琴FAQ+退换/质保/发票说明',
     '—', 'FAQ展开率', '≥10%', '12%',
     '手风琴单开互斥；答案≤3行；客服入口常驻', '展开事件埋点'),
]

# ============ 机械勾稽断言 ============
assert len(SKUS) == 6 and len(FLOORS) == 8 and len(COMPONENTS) == 7 and len(CHANNELS) == 5
assert abs(sum(s['share'] for s in SKUS) - 1.0) < 1e-9
assert TOTAL_UV == 360000 and MOBILE_UV == 338400 and abs(MOBILE_SHARE - 0.94) < 1e-9
assert CLICK == 28800 and CART == 11520 and ORDER == 5760 and PAID == 5299
assert UNITS == 5511 and TOTAL_STOCK == 7800
assert sum(PER_SKU_UNITS) == UNITS
assert all(u <= s['stock'] for u, s in zip(PER_SKU_UNITS, SKUS))
assert COMP_COST == 50000.0 and BUDGET_TOTAL == PAGE_BUDGET == 160000.0
assert abs(AOV - 171.6) < 1e-6 and abs(MARGIN_W - 88.22) < 1e-6


def r2(x):
    return round(x + 1e-9, 2)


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
    fill_sheet(ws, title, ['项目', '内容'], rows, [22, 120])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


# ============ 附件01 新品首发策略与页面目标 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '产品档案与首发档期'
kv_sheet(ws, f'{BRAND} · {PAGE_NAME} · 产品档案与首发档期', [
    ('品牌', BRAND),
    ('产品', f'{PRODUCT}（350/450ml双容量，SKU前缀DR）'),
    ('页面类型', '新品首发落地页（卖点+规格+信任背书+SKU选购）'),
    ('设计冻结日', FREEZE_DATE),
    ('页面上线', f'{ONLINE_AT}（App+小程序H5双端同结构）'),
    ('首发开售', f'{LAUNCH_DATE} 10:00'),
    ('首发售卖期', f'{LAUNCH_DATE} 10:00 ~ {SALE_END} 24:00，共7天'),
    ('承载端约束', '移动端优先；PC仅做适配不做独立设计；移动端UV占比要求≥92%'),
    ('页面预算', f'¥{PAGE_BUDGET:,.0f}（五项分项见「预算分项」表）'),
])
ws = wb.create_sheet('页面目标')
fill_sheet(ws, '首发期页面目标（可由附件05漏斗复算）',
           ['指标', '目标/预测值', '口径'], [
    ('首发期页面UV', f'{TOTAL_UV:,}', '5渠道合计，见附件05'),
    ('移动端UV占比', f'{MOBILE_UV:,}/{TOTAL_UV:,}={pct1(MOBILE_UV, TOTAL_UV)}%', '≥92%要求'),
    ('首屏CTA点击', f'{CLICK:,}', f'UV×{R_CTR * 100:.1f}%'),
    ('加购人数', f'{CART:,}', f'点击×{R_CART * 100:.0f}%'),
    ('下单人数', f'{ORDER:,}', f'加购×{R_ORDER * 100:.0f}%'),
    ('支付订单', f'{PAID:,}', f'下单×{R_PAY * 100:.0f}%'),
    ('预计售出件数', f'{UNITS:,}', f'支付订单×件单{UNITS_PER_ORDER}'),
    ('首发库存总量', f'{TOTAL_STOCK:,}', '6 SKU×1,300件'),
    ('库存利用率', f'{pct1(UNITS, TOTAL_STOCK)}%', '5,511/7,800'),
    ('AOV（客单价）', f'¥{AOV:.2f}', '按SKU销量占比加权'),
    ('GMV', f'≈¥{GMV:,.1f}', '支付订单×AOV'),
    ('预估毛利', f'≈¥{MARGIN_TOTAL:,.1f}', '件数×加权单件毛利'),
], [22, 30, 70])
ws = wb.create_sheet('预算分项')
fill_sheet(ws, '页面预算分项（合计¥160,000）',
           ['分项', '金额（元）', '用途/勾稽'], BUDGET, [22, 14, 100])
save(wb, ATT, '附件01_新品首发策略与页面目标.xlsx')

# ============ 附件02 页面模块与楼层规范 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '楼层规范'
fill_sheet(ws, f'{PAGE_NAME} · 8楼层结构规范',
           ['楼层ID', '楼层名称', '排序', '核心模块', '承载组件', '转化目标指标', '验收值', '设计假设', '移动端优先约束', '验收方式'],
           FLOORS, [8, 12, 7, 52, 14, 20, 14, 18, 52, 14])
ws = wb.create_sheet('页面级移动端约束')
fill_sheet(ws, '页面级移动端优先约束（10条）',
           ['约束项', '规则', '验收方式'], [
    ('移动端优先', '页面结构按375px竖屏设计；PC端仅做居中适配，不做独立楼层与交互', '设计稿双端走查'),
    ('首屏一屏原则', 'F01首屏内必须含主视觉+价格+CTA+倒计时，不出现第二屏核心信息', '首屏截图核验'),
    ('LCP≤2.5s', '首屏最大内容绘制≤2.5s（4G环境）；主视觉≤500KB、卖点卡单图≤300KB', '性能监控RUM'),
    ('触控热区', '所有可点元素热区≥44×44px；按钮间距≥8px', '走查+自动化检测'),
    ('吸底购买栏', 'F06 SKU选择器与购买按钮吸底常驻；滚动时不遮挡正文；客服悬浮球离吸底栏≥8px', '滚动场景走查'),
    ('竖屏9:16', '主视觉与短视频按9:16竖屏出素材；横屏仅做安全区适配', '素材验收'),
    ('弱网降级', '4G弱网下图片转占位渐进加载、视频转GIF兜底、券与赠品状态本地缓存', '弱网注入测试'),
    ('弹层频控', '券浮层每会话≤1次、24h≤2次、关闭后72h不再弹；不遮挡F06购买按钮', '埋点+走查'),
    ('库存态同步', 'SKU售罄置灰「已售罄」；券/赠品名额实时同步，发完即止', '库存接口联调'),
    ('无障碍与合规', '对比度≥4.5:1、价格与划线价标注清晰、广告法用语无绝对化表述', '合规走查'),
], [18, 96, 30])
ws = wb.create_sheet('楼层排序逻辑')
kv_sheet(ws, '楼层排序逻辑（认知→兴趣→信任→决策→行动）', [
    ('排序原则', 'F01~F02解决认知（是什么/为什么买）、F03解决兴趣（场景代入）、F04~F05解决信任（参数/背书）、F06~F07解决决策（选购/权益）、F08承接行动后问题（FAQ/售后）。'),
    ('决策前置', 'SKU选购F06必须位于信任背书F05之后、FAQ之前；首发权益F07紧邻选购区承接券与赠品转化。'),
    ('首屏原则', 'F01一屏内完成「看见卖点+看到价格+点CTA」，不把参数与评价前置到首屏。'),
    ('差异化口径', '本页为新品首发结构：用开售/结束倒计时、首发券名额、首发赠品与种子评价建立首发稀缺与信任；不采用清仓页的库存水位/替代推荐，也不采用跨境落地页的多语言/关税/物流说明。'),
])
save(wb, ATT, '附件02_页面模块与楼层规范.xlsx')

# ============ 附件03 营销组件库与投放规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '组件清单'
comp_rows = [(cid, ctype, pos, rule, freq, metric, f'{rate * 100:.1f}%', f'{int(round(TOTAL_UV * rate)):,}', cost_rule, f'¥{cost:,.0f}')
             for cid, ctype, pos, rule, freq, metric, rate, cost_rule, cost in COMPONENTS]
fill_sheet(ws, '营销组件库（7个组件）',
           ['组件ID', '组件类型', '展示位置', '展示规则', '频控/展示规则', '指标', '比率假设', '预估互动量（UV×比率）', '成本口径', '成本（元）'],
           comp_rows, [9, 22, 20, 66, 38, 9, 10, 22, 44, 12])
ws = wb.create_sheet('预算勾稽')
fill_sheet(ws, '组件成本与页面预算勾稽', ['项目', '金额（元）', '勾稽说明'], [
    ('CMP-02首单券成本', COUPON_COST, f'¥{COUPON_FACE:.0f}/张×{COUPON_QTY:,}张名额，按全额核销预留'),
    ('CMP-03赠品成本', GIFT_COST, f'¥{GIFT_UNIT_COST:.0f}/份×{GIFT_QTY:,}份（前{GIFT_QTY:,}笔支付订单）'),
    ('营销组件激励成本合计', COMP_COST, f'=券{COUPON_COST:,.0f}+赠品{GIFT_COST:,.0f}={COMP_COST:,.0f}'),
    ('营销组件激励预算（附件01）', 50000.0, '组件成本合计=预算，勾稽一致'),
    ('页面预算总额', PAGE_BUDGET, '附件01五项分项合计'),
    ('组件成本占页面预算', f'{pct1(COMP_COST, PAGE_BUDGET)}%', f'{COMP_COST:,.0f}/{PAGE_BUDGET:,.0f}'),
], [30, 14, 80])
ws = wb.create_sheet('频控与展示规则汇总')
fill_sheet(ws, '组件频控与展示规则汇总',
           ['组件ID', '频控规则', '关闭/衰减策略', '名额/上限'], [
    ('CMP-01', '常驻展示', '不适用', '无上限'),
    ('CMP-02', '每会话≤1次、24h≤2次', '关闭后72h内不再弹', '3,200张先到先得'),
    ('CMP-03', '常驻展示（F07楼层内）', '名额发完后横幅自动下线', '2,000份'),
    ('CMP-04', '常驻展示', '不适用', '无上限'),
    ('CMP-05', '常驻展示', '真实评价≥10条后种子评价占比降至≤30%', '20条种子评价'),
    ('CMP-06', '常驻展示', '不适用', '无上限'),
    ('CMP-07', '常驻展示', '不适用', '无上限'),
], [9, 40, 50, 24])
save(wb, ATT, '附件03_营销组件库与投放规则.xlsx')

# ============ 附件04 SKU与库存数据 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'SKU矩阵'
sku_rows = [(s['sku'], f"{s['capacity']}ml", s['color'], f'¥{s["price"]:.0f}', f'¥{s["list_price"]:.0f}',
             f'立省¥{s["list_price"] - s["price"]:.0f}', f'¥{s["cost"]:.0f}', f'¥{UNIT_COST_FULFILL:.1f}',
             s['stock'], f'{s["share"] * 100:.0f}%', f'{u:,}')
            for s, u in zip(SKUS, PER_SKU_UNITS)]
fill_sheet(ws, 'SKU矩阵（2容量×3颜色=6 SKU）',
           ['SKU号', '容量', '颜色', '首发价', '划线价', '立省额', '采购成本', '履约成本', '首发库存（件）', '销量占比', '预计售出件数'],
           sku_rows, [14, 8, 10, 10, 10, 10, 11, 11, 14, 10, 14])
ws = wb.create_sheet('库存销量勾稽')
fill_sheet(ws, '库存与销量勾稽', ['项目', '数值', '口径/勾稽'], [
    ('SKU数量', len(SKUS), '2容量×3颜色'),
    ('每SKU首发库存', STOCK_PER_SKU, '件'),
    ('首发库存合计', TOTAL_STOCK, f'{len(SKUS)}×{STOCK_PER_SKU:,}={TOTAL_STOCK:,}件'),
    ('支付订单（漏斗）', PAID, f'UV{TOTAL_UV:,}×{R_CTR * 100:.1f}%×{R_CART * 100:.0f}%×{R_ORDER * 100:.0f}%×{R_PAY * 100:.0f}%'),
    ('件单价', UNITS_PER_ORDER, '件/单'),
    ('预计售出件数', UNITS, f'{PAID:,}×{UNITS_PER_ORDER}={UNITS:,}件'),
    ('库存利用率', f'{pct1(UNITS, TOTAL_STOCK)}%', f'{UNITS:,}/{TOTAL_STOCK:,}'),
    ('最小余量SKU', f'{TIGHTEST_SKU[1]["sku"]}（{TIGHTEST_SKU[1]["color"]}{TIGHTEST_SKU[1]["capacity"]}ml）',
     f'分摊{TIGHTEST_SKU[0]:,}件/库存{TIGHTEST_SKU[1]["stock"]:,}件，余{TIGHTEST_SLACK}件'),
    ('分摊合计校验', sum(PER_SKU_UNITS), '＋'.join(f'{u:,}' for u in PER_SKU_UNITS)+f'={sum(PER_SKU_UNITS):,}件'),
    ('库存充足性', '通过', f'全部SKU分摊≤各自库存{STOCK_PER_SKU:,}件'),
], [22, 30, 90])
ws = wb.create_sheet('价格成本口径')
fill_sheet(ws, '价格、成本与毛利口径', ['项目', '350ml', '450ml', '说明'], [
    ('首发价', f'¥{PRICE_350:.0f}', f'¥{PRICE_450:.0f}', '附件01/04一致'),
    ('划线价', f'¥{SPECS[0][2]:.0f}', f'¥{SPECS[1][2]:.0f}', '划线价≥首发价'),
    ('立省额', f'¥{SPECS[0][2] - SPECS[0][1]:.0f}', f'¥{SPECS[1][2] - SPECS[1][1]:.0f}', '划线价−首发价'),
    ('采购成本', f'¥{SPECS[0][3]:.0f}', f'¥{SPECS[1][3]:.0f}', '供应链报价'),
    ('履约成本', f'¥{UNIT_COST_FULFILL:.1f}', f'¥{UNIT_COST_FULFILL:.1f}', '仓储+物流+打包'),
    ('单件毛利', f'¥{MARGIN_350:.1f}', f'¥{MARGIN_450:.1f}', '首发价−采购−履约'),
    ('毛利率', f'{pct1(MARGIN_350, PRICE_350)}%', f'{pct1(MARGIN_450, PRICE_450)}%', '单件毛利/首发价'),
    ('销量占比合计', f'{MIX_350 * 100:.0f}%', f'{MIX_450 * 100:.0f}%',
     '350ml三色' + '+'.join(f'{int(s["share"] * 100)}' for s in SKUS if s['capacity'] == 350)
     + f'={MIX_350 * 100:.0f}%；450ml三色' + '+'.join(f'{int(s["share"] * 100)}' for s in SKUS if s['capacity'] == 450)
     + f'={MIX_450 * 100:.0f}%'),
], [18, 12, 12, 76])
save(wb, ATT, '附件04_SKU与库存数据.xlsx')

# ============ 附件05 流量结构与转化基准 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '渠道流量分配'
ch_rows = [(name, f'{uv:,}', f'{m * 100:.0f}%', f'{int(round(uv * m)):,}') for name, uv, m in CHANNELS]
ch_rows.append(('合计', f'{TOTAL_UV:,}', f'{MOBILE_SHARE * 100:.1f}%', f'{MOBILE_UV:,}'))
fill_sheet(ws, '首发期流量渠道分配（UV）', ['渠道', 'UV', '移动端占比', '移动端UV'], ch_rows, [30, 12, 14, 14])
ws = wb.create_sheet('转化基准与设计假设')
fill_sheet(ws, '转化漏斗基准与本页设计假设', ['漏斗环节', '行业基准区间', '本页设计假设', '说明'], [
    ('UV→首屏CTA点击', '5%~10%', f'{R_CTR * 100:.1f}%', '首发页CTA含立即抢购+预约，假设偏上区间'),
    ('点击→加购', '25%~45%', f'{R_CART * 100:.0f}%', 'SKU选购吸底栏承接'),
    ('加购→下单', '45%~60%', f'{R_ORDER * 100:.0f}%', '首发券+赠品促进临门一脚'),
    ('下单→支付', '90%~96%', f'{R_PAY * 100:.0f}%', '支付环节常规流失'),
    ('件单价', '1.0~1.2件/单', f'{UNITS_PER_ORDER}', '双容量/多色轻度连购假设'),
], [22, 18, 18, 80])
ws = wb.create_sheet('AOV与件单假设')
kv_sheet(ws, 'AOV、件单与GMV口径', [
    ('AOV口径', f'AOV=Σ(SKU销量占比×首发价)=0.58×{PRICE_350:.0f}+0.42×{PRICE_450:.0f}=¥{AOV:.2f}；订单规格分布近似件数分布（件单{UNITS_PER_ORDER}）。'),
    ('GMV口径', f'GMV=支付订单{PAID:,}×AOV¥{AOV:.2f}≈¥{GMV:,.1f}。'),
    ('毛利口径', f'单件毛利=首发价−采购成本−履约成本：350ml=¥{MARGIN_350:.1f}、450ml=¥{MARGIN_450:.1f}；加权¥{MARGIN_W:.2f}/件；预估毛利={UNITS:,}件×¥{MARGIN_W:.2f}≈¥{MARGIN_TOTAL:,.1f}。'),
    ('基准说明', '行业基准区间为母婴新品首发页经验区间；本页假设均落在区间内，偏乐观处（CTA点击8.0%、加购40%）以首发券与赠品激励支撑，监控期按周复核。'),
])
save(wb, ATT, '附件05_流量结构与转化基准.xlsx')

# ============ 交付物：首发页结构方案 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '页面结构总览'
fill_sheet(ws, f'{BRAND} · {PAGE_NAME}结构方案（{LAUNCH_DATE}首发）',
           ['楼层ID', '楼层名称', '排序', '核心模块', '承载组件', '转化目标（指标/验收/假设）', '移动端优先约束'],
           [(fid, name, order, module, comp,
             f'{metric}：验收{acc}，假设{assume}', mobile) for fid, name, order, module, comp, metric, acc, assume, mobile, _ in FLOORS],
           [8, 12, 7, 46, 14, 40, 56])
ws = wb.create_sheet('营销组件配置')
comp_rows2 = [(cid, ctype, pos, rule, freq, metric, f'{rate * 100:.1f}%', f'{int(round(TOTAL_UV * rate)):,}', cost_rule, f'¥{cost:,.0f}')
              for cid, ctype, pos, rule, freq, metric, rate, cost_rule, cost in COMPONENTS]
fill_sheet(ws, '营销组件配置明细（7个组件）',
           ['组件ID', '组件类型', '展示位置', '展示规则', '频控', '指标', '比率假设', '预估互动量', '成本口径', '成本（元）'],
           comp_rows2, [9, 22, 20, 60, 36, 9, 10, 18, 42, 12])
ws = wb.create_sheet('SKU选购模块设计')
sku_rows2 = [(s['sku'], f"{s['capacity']}ml", s['color'], f'¥{s["price"]:.0f}', f'¥{s["list_price"]:.0f}',
              f'¥{s["cost"]:.0f}', f'{s["stock"]:,}', f'{s["share"] * 100:.0f}%',
              f'{u:,}', f'{s["stock"] - u}（余量）') for s, u in zip(SKUS, PER_SKU_UNITS)]
fill_sheet(ws, 'SKU矩阵与选购模块规则', ['SKU号', '容量', '颜色', '首发价', '划线价', '采购成本', '首发库存', '销量占比', '预计售出件数', '库存余量'],
           sku_rows2, [14, 8, 10, 10, 10, 11, 12, 10, 14, 12])
ws = wb.create_sheet('选购模块规则')
kv_sheet(ws, 'SKU选购模块规则', [
    ('选择器', '容量×颜色二维选择器；数量步进1~9件默认1件；已售罄SKU置灰「已售罄」；选中态高亮。'),
    ('吸底购买栏', '常驻底部含SKU摘要/数量/总价/「立即抢购」按钮；滚动时不遮挡正文；与客服悬浮球避让≥8px。'),
    ('券与赠品联动', f'首单券{COUPON_QTY:,}张与赠品{GIFT_QTY:,}份名额实时同步，发完即止并自动下线对应组件。'),
    ('库存校验', f'各SKU预计售出件数均≤首发库存{STOCK_PER_SKU:,}件；最小余量SKU={TIGHTEST_SKU[1]["sku"]}余{TIGHTEST_SLACK}件。'),
])
ws = wb.create_sheet('转化预测与GMV测算')
fill_sheet(ws, '逐级漏斗与GMV测算', ['环节', '计算', '结果', '校验'], [
    ('页面UV', '5渠道合计', f'{TOTAL_UV:,}', '＋'.join(f'{uv:,}' for _, uv, _ in CHANNELS)),
    ('首屏CTA点击', f'{TOTAL_UV:,}×{R_CTR * 100:.1f}%', f'{CLICK:,}', '行业基准5%~10%内'),
    ('加购', f'{CLICK:,}×{R_CART * 100:.0f}%', f'{CART:,}', '基准25%~45%内'),
    ('下单', f'{CART:,}×{R_ORDER * 100:.0f}%', f'{ORDER:,}', '基准45%~60%内'),
    ('支付订单', f'{ORDER:,}×{R_PAY * 100:.0f}%', f'{PAID:,}', '基准90%~96%内'),
    ('预计售出件数', f'{PAID:,}×件单{UNITS_PER_ORDER}', f'{UNITS:,}', f'≤首发库存{TOTAL_STOCK:,}件'),
    ('AOV', f'{MIX_350 * 100:.0f}%×{PRICE_350:.0f}+{MIX_450 * 100:.0f}%×{PRICE_450:.0f}', f'¥{AOV:.2f}', '按SKU销量占比加权'),
    ('GMV', f'{PAID:,}×¥{AOV:.2f}', f'≈¥{GMV:,.1f}', f'≈¥{GMV / 10000:.2f}万'),
    ('单件毛利', f'350ml:{PRICE_350:.0f}−{SPECS[0][3]:.0f}−{UNIT_COST_FULFILL:.1f}={MARGIN_350:.1f}；450ml:{PRICE_450:.0f}−{SPECS[1][3]:.0f}−{UNIT_COST_FULFILL:.1f}={MARGIN_450:.1f}',
     f'加权¥{MARGIN_W:.2f}', f'毛利率{pct1(MARGIN_350, PRICE_350)}%/{pct1(MARGIN_450, PRICE_450)}%'),
    ('预估毛利', f'{UNITS:,}件×¥{MARGIN_W:.2f}', f'≈¥{MARGIN_TOTAL:,.1f}', f'覆盖页面预算{PAGE_BUDGET:,.0f}约{MARGIN_TOTAL / PAGE_BUDGET:.1f}倍'),
    ('库存利用率', f'{UNITS:,}/{TOTAL_STOCK:,}', f'{pct1(UNITS, TOTAL_STOCK)}%', f'最小余量{TIGHTEST_SLACK}件'),
], [18, 66, 18, 56])
ws = wb.create_sheet('页面预算勾稽')
bud_rows = [(name, f'¥{amt:,.0f}', usage) for name, amt, usage in BUDGET]
bud_rows.append(('合计', f'¥{BUDGET_TOTAL:,.0f}', '五项分项合计=页面预算'))
bud_rows.append(('营销组件激励核对', f'¥{COMP_COST:,.0f}',
                 f'首单券{COUPON_FACE * COUPON_QTY:,.0f}+赠品{GIFT_UNIT_COST * GIFT_QTY:,.0f}={COMP_COST:,.0f}=组件预算'))
fill_sheet(ws, '页面预算勾稽（¥160,000）', ['分项', '金额（元）', '用途/勾稽'], bud_rows, [22, 14, 100])
ws = wb.create_sheet('验收标准与监控指标')
fill_sheet(ws, '上线前检查点与上线后KPI', ['类别', '检查点/KPI', '目标/阈值', '频率'], [
    ('上线前检查点', '双端（App+小程序H5）楼层渲染与交互走查', '8楼层全部正常', '上线前1次'),
    ('上线前检查点', '弱网（4G限速）降级验证', '图片占位/视频GIF兜底/券状态缓存', '上线前1次'),
    ('上线前检查点', '弹层频控验证（每会话≤1次/24h≤2次/72h不再弹）', '与附件03一致', '上线前1次'),
    ('上线前检查点', f'券{COUPON_QTY:,}张与赠品{GIFT_QTY:,}份库存同步', '名额实时一致、发完即止', '上线前1次'),
    ('上线前检查点', '吸底栏与客服悬浮球避让验证', '悬浮球离吸底栏≥8px', '上线前1次'),
    ('上线后KPI', '首屏CTA点击率', '≥7.5%（假设8.0%）', '每日'),
    ('上线后KPI', '点击→加购率', '≥35%（假设40%）', '每日'),
    ('上线后KPI', '加购→支付转化', '≥42%（假设46%链路）', '每日'),
    ('上线后KPI', '券核销率/赠品发放率', '券≤3,200张、赠品≤2,000份', '每日'),
    ('上线后KPI', 'SKU库存水位预警', '单SKU分摊达80%库存触发补货评估', '每日'),
    ('上线后KPI', 'LCP与错误率', 'LCP≤2.5s、JS错误率<0.5%', '实时'),
], [16, 52, 44, 12])
save(wb, DEL, '恒温学饮杯Pro新品首发页结构方案.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('page', OrderedDict([('name', PAGE_NAME), ('brand', BRAND), ('product', PRODUCT),
                          ('online_at', ONLINE_AT), ('launch_date', LAUNCH_DATE), ('sale_end', SALE_END),
                          ('freeze_date', FREEZE_DATE), ('platforms', 'App+小程序H5（PC仅适配）'),
                          ('mobile_share_req', '≥92%'), ('budget_yuan', PAGE_BUDGET)])),
    ('floors', {'count': len(FLOORS), 'order': [f[0] for f in FLOORS],
                 'ids': [f'{f[0]}-{f[1]}' for f in FLOORS]}),
    ('components', {'count': len(COMPONENTS),
                     'rate_assumptions': {c[0]: {'metric': c[5], 'rate': c[6]} for c in COMPONENTS},
                     'est_interactions': {c[0]: int(round(TOTAL_UV * c[6])) for c in COMPONENTS},
                     'cost_yuan': {c[0]: c[8] for c in COMPONENTS},
                     'cost_total_yuan': COMP_COST}),
    ('skus', {'count': len(SKUS), 'stock_per_sku': STOCK_PER_SKU, 'total_stock': TOTAL_STOCK,
               'price_350': PRICE_350, 'price_450': PRICE_450,
               'list_price_350': SPECS[0][2], 'list_price_450': SPECS[1][2],
               'cost_350': SPECS[0][3], 'cost_450': SPECS[1][3],
               'fulfill_cost': UNIT_COST_FULFILL,
               'sales_share': [s['share'] for s in SKUS],
               'est_units_per_sku': PER_SKU_UNITS,
               'tightest_sku': TIGHTEST_SKU[1]['sku'], 'tightest_sku_slack': TIGHTEST_SLACK}),
    ('funnel', OrderedDict([
        ('uv', TOTAL_UV), ('channels', {c[0]: c[1] for c in CHANNELS}),
        ('mobile_uv', MOBILE_UV), ('mobile_share', round(MOBILE_SHARE, 4)),
        ('rates', {'uv_to_click': R_CTR, 'click_to_cart': R_CART, 'cart_to_order': R_ORDER,
                    'order_to_pay': R_PAY, 'units_per_order': UNITS_PER_ORDER}),
        ('click', CLICK), ('cart', CART), ('order', ORDER), ('paid', PAID), ('units', UNITS),
    ])),
    ('gmv', OrderedDict([('aov', r2(AOV)), ('gmv_yuan', r2(GMV)), ('gmv_wan', round(GMV / 10000, 2)),
                          ('margin_350', r2(MARGIN_350)), ('margin_450', r2(MARGIN_450)),
                          ('margin_weighted', r2(MARGIN_W)), ('margin_total_yuan', r2(MARGIN_TOTAL)),
                          ('utilization_pct', pct1(UNITS, TOTAL_STOCK))])),
    ('budget', OrderedDict([('total_yuan', BUDGET_TOTAL),
                             ('items', {b[0]: b[1] for b in BUDGET}),
                             ('component_cost_yuan', COMP_COST),
                             ('coupon_cost_yuan', COUPON_COST), ('gift_cost_yuan', GIFT_COST)])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; GMV', stats['gmv']['gmv_yuan'], 'units', UNITS, 'paid', PAID)
