#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037414815502122 定义店铺页面结构（P2 meta_hit=false）
# 场景：棉朵BloomBaby「年货清仓会场」H5页面结构方案——倒计时+库存水位+替代推荐防跳失；关键数字均机械重算。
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
CAMPAIGN = '年货清仓会场'
ACT_NAME = '年末清仓季'
START, END, DAYS = '2025-12-01', '2025-12-20', 20
DAILY_UV = 8500
TOTAL_UV = DAILY_UV * DAYS                      # 170,000
MOBILE_SHARE, PC_SHARE = 0.86, 0.14
MOBILE_UV = int(TOTAL_UV * MOBILE_SHARE)        # 146,200
PC_UV = TOTAL_UV - MOBILE_UV                    # 23,800

CTR, ADDCART, ORDER, PAY = 0.095, 0.20, 0.70, 0.90
CLICKS = int(TOTAL_UV * CTR)                    # 16,150
ADDCART_N = int(CLICKS * ADDCART)               # 3,230
ORDERS_PRE = int(ADDCART_N * ORDER)             # 2,261
ORDERS = int(ORDERS_PRE * PAY + 0.5)            # 2,035 (2,034.9 四舍五入)
AOV = 168.0
GMV = ORDERS * AOV                              # 341,880
UNIT_PER_ORDER = 1.5
UNITS_SOLD = int(ORDERS * UNIT_PER_ORDER + 0.5)  # 3,053 (3,052.5 四舍五入)
GMV_TARGET, SELLTHRU_TARGET, UV_TARGET = 330000, 85.0, 170000

# 上期（2025-09换季清仓会场）漏斗基准
BENCH = OrderedDict([('ctr', 0.082), ('addcart', 0.195), ('order', 0.66), ('pay', 0.89),
                     ('aov', 172.0), ('unit_per_order', 1.4)])

TRAFFIC = [  # 来源, UV, 占比说明
    ('App Push召回', 51000, '老客Push+弃购召回'),
    ('站内banner与搜索', 42500, 'App首页banner+站内搜索'),
    ('平台搜索「清仓」', 25500, '应用商店/浏览器搜索词'),
    ('信息流广告', 20400, '信息流清仓会场投放'),
    ('CRM短信', 17000, '短信召回链接'),
    ('老客会场页', 13600, '会员中心会场入口'),
]
CROWDS = [
    ('高价值会员', 42000, '近90天GMV top20%会员，推券优先'),
    ('老客回访', 68000, '90天内有过购买的存量用户'),
    ('弃购挽回', 15000, '近7天加购未支付人群'),
    ('渠道新客', 25000, '首购未满30天新客'),
]

# ============ 楼层/模块/预算规则 ============
FLOORS = [
    # floor_id, 名称, 允许模块类型, 模块数上限, 转化目标
    ('F1', '首屏Banner区', '首屏Banner/全局倒计时条/清仓券领取组件', 3,
     '承接100%页面UV首屏曝光；倒计时曝光率≥98%；券领取率≥10%'),
    ('F2', '品类锚点导航', '横向锚点条', 2, '锚点点击率≥12%'),
    ('F3', '主会场商品瀑布流', '清仓商品瀑布流（含库存水位标）', 2,
     '商品卡CTR≥9.5%；承接≥60%商品点击'),
    ('F4', '清仓榜单专区', '实时热销榜/品类会场入口卡', 3,
     '榜单曝光→点击率≥8%；品类入口CTR≥5%'),
    ('F5', '库存水位与替代推荐专区', '水位图例/即将售罄专区/售罄替代推荐位', 3,
     '专区CTR≥10%；替代卡CTR≥35%'),
    ('F6', '清仓规则与FAQ', '规则说明/FAQ手风琴', 3, 'FAQ展开率≥8%'),
    ('F7', '底部悬浮组件', '凑单进度条/客服入口', 3,
     '凑单条曝光→点击≥6%；客服入口CTR≥2%'),
]
MODULES = [
    # module_id, floor, 组件类型, 展示规则, 移动端约束, 转化目标, 预算归属
    ('M01', 'F1', '首屏Banner主视觉', '清仓主题主KV，突出最高折扣与券机制', '375px基准、≤200KB、首屏一屏内', '首屏曝光承接', 'F1'),
    ('M02', 'F1', '全局活动倒计时条', '距2025-12-20 24:00结束，天/时/分/秒，全局唯一', '首屏区内展示，活动结束自动下线', '曝光率≥98%', 'F1'),
    ('M03', 'F1', '清仓券领取组件', '满¥99减¥10/满¥199减¥25，每人限领1张', '一屏内可见，领取后置灰', '券领取率≥10%', 'F1'),
    ('M04', 'F2', '横向锚点条', '纸尿裤/奶粉/辅食/洗护4锚点，点击平滑滚动到对应楼层', '横向滚动、热区≥44px', '锚点CTR≥12%', 'F2'),
    ('M05', 'F3', '清仓商品瀑布流', '移动端双列24卡；卡片=图/清仓价/原价划线/水位标/按钮', '双列、卡片热区≥44px', 'CTR≥9.5%、承接≥60%点击', 'F3'),
    ('M06', 'F4', '实时热销榜', 'TOP10按支付订单数滚动更新', '榜单卡复用瀑布流样式', '曝光→点击≥8%', 'F4'),
    ('M07', 'F4', '品类会场入口卡', '4品类聚合页入口，带品类动销角标', '单行4入口卡', 'CTR≥5%', 'F4'),
    ('M08', 'F5', '水位图例说明', '四级水位图例+「仅剩X件」口径说明', '图文卡，≤3屏', '辅助理解', 'F5'),
    ('M09', 'F5', '「即将售罄」专区', '告急级8个SKU聚合，红色水位标置顶', '专区≤2屏', 'CTR≥10%', 'F5'),
    ('M10', 'F5', '售罄替代推荐位', '4个售罄坑位嵌套替代卡（共5张），标注「相似好物」', '每坑位≤3卡', '替代卡CTR≥35%', 'F5'),
    ('M11', 'F6', '清仓规则说明', '定价公式/券规则/库存口径/物流时效', '手风琴折叠', '阅读辅助', 'F6'),
    ('M12', 'F6', 'FAQ手风琴', '券使用/库存刷新/售罄替代/退换≥4条', '点击展开', '展开率≥8%', 'F6'),
    ('M13', 'F7', '凑单进度条', '未达门槛显示「再买¥X享满减」，达标后切换券入口', '底部悬浮不遮挡商品卡', '曝光→点击≥6%', 'F7'),
    ('M14', 'F7', '客服咨询入口', '在线客服/工单入口', '右下悬浮球', 'CTR≥2%', 'F7'),
]
assert len(MODULES) == 14

# 预算：投放预算¥96,000按楼层上限封顶；制作费¥48,000另计
BUDGET_TOTAL_PAGE = 144000
BUDGET_MAKE = 48000            # 视觉18,000+前端联调22,000+测试上线8,000
BUDGET_SPEND = 96000
BUDGET_CAP = {'F1': 0.30, 'F2': 0.25, 'F3': 0.05, 'F4': 0.15, 'F5': 0.10, 'F6': 0.05, 'F7': 0.10}
BUDGET_SUGGEST = {'F1': 30000, 'F2': 25000, 'F3': 3000, 'F4': 15000, 'F5': 9000, 'F6': 4000, 'F7': 10000}
BUDGET_FINAL, BUDGET_RELEASED = {}, {}
for f, _, _, _, _ in FLOORS:
    cap = int(BUDGET_SPEND * BUDGET_CAP[f])
    sug = BUDGET_SUGGEST[f]
    BUDGET_FINAL[f] = min(sug, cap)
    BUDGET_RELEASED[f] = sug - BUDGET_FINAL[f]
BUDGET_ALLOC = sum(BUDGET_FINAL.values())
assert BUDGET_ALLOC == 92800 and sum(BUDGET_RELEASED.values()) == 3200

# ============ 防跳失组件 ============
ANTI_BOUNCE = [
    ('BF-01', '售罄替换推荐卡', '嵌入售罄商品卡内，展示TOP1~3张同约束替代卡并标注「相似好物/口味可能不同」',
     '替代卡CTR≥35%；承接支付转化≥12%', '售罄卡曝光时随卡渲染'),
    ('BF-02', '加购失败挽留弹层', '库存变动/限购/券失效导致加购失败时触发，推替代SKU+清仓券',
     '弹层→加购挽回≥15%', '加购接口返回失败时'),
    ('BF-03', '浏览深度浮层', '单会话浏览≥8个商品卡且未加购时触发底部浮层，推清仓券+热销替代',
     '浮层CTR≥8%；浮层→加购≥10%', '第8个商品卡曝光且加购=0'),
    ('BF-04', '清仓券到期提醒', '券领取后有效期≤24h未使用触发App Push/弹层提醒',
     '提醒→领券/用券率≥20%', '券剩余有效期≤24h'),
]
SOLDOUT_CLICKS = int(CLICKS / 24 * 4 + 0.5)          # 2,692
ALT_CLICKS = int(SOLDOUT_CLICKS * 0.35 + 0.5)       # 942
ALT_ORDERS = int(ALT_CLICKS * 0.12 + 0.5)           # 113
ALT_ORDER_SHARE = round(ALT_ORDERS / ORDERS * 100, 1)  # 5.6

# ============ 商品池 ============
# code, 品类, 名称, 规格, 原价, 清仓折扣(折后占比), 可售库存, 日均销量, 替代约束标签, 状态备注
SKUS = [
    ('BB-NB28', '纸尿裤', '云朵柔软纸尿裤', 'NB码28片装', 159, 0.56, 420, 38, 'NB码', ''),
    ('BB-S36', '纸尿裤', '云朵柔软纸尿裤', 'S码36片装', 169, 0.55, 380, 35, 'S码', ''),
    ('BB-M44', '纸尿裤', '云朵柔软纸尿裤', 'M码44片装', 190, 0.50, 210, 30, 'M码', ''),
    ('BB-L48', '纸尿裤', '云朵柔软纸尿裤', 'L码48片装', 199, 0.52, 95, 24, 'L码', ''),
    ('BB-XL52', '纸尿裤', '云朵柔软纸尿裤', 'XL码52片装', 219, 0.55, 60, 18, 'XL码', ''),
    ('BB-NB24C', '纸尿裤', '云朵纸尿裤NB码24片装', '旧版清仓', 179, 0.45, 0, 0, 'NB码', '清仓专属旧版'),
    ('BB-YF3', '奶粉', '优益素3段成长期奶粉', '800g罐装', 398, 0.60, 400, 26, '3段', ''),
    ('BB-YF1', '奶粉', '优益素1段婴儿配方奶粉', '900g罐装', 428, 0.62, 350, 24, '1段', ''),
    ('BB-YF2', '奶粉', '优益素2+段较大婴儿奶粉', '750g罐装', 368, 0.58, 180, 22, '2+段', ''),
    ('BB-A23', '奶粉', '棉朵有机A2α-乳蛋白奶粉', '3段800g', 458, 0.65, 70, 16, '3段', ''),
    ('BB-YG3', '奶粉', '棉朵进口绵羊奶粉', '3段800g', 528, 0.67, 45, 15, '3段', ''),
    ('BB-YF2C', '奶粉', '优益素2+段奶粉750g', '旧版清仓', 398, 0.55, 0, 0, '2+段', '清仓专属旧版'),
    ('BB-MF25', '辅食', '宝宝米粉', '原味250g', 59, 0.54, 240, 20, '米粉', ''),
    ('BB-GNB', '辅食', '莓果果泥吸吸袋', '120g', 29, 0.52, 190, 18, '果泥', ''),
    ('BB-GLN', '辅食', '雪花梨泥吸吸袋', '120g', 32, 0.50, 130, 16, '果泥', ''),
    ('BB-HLS', '辅食', '胡萝卜泥吸吸袋', '120g', 29, 0.55, 55, 14, '蔬菜泥', ''),
    ('BB-XLH', '辅食', '西蓝花泥吸吸袋', '120g', 29, 0.59, 30, 12, '蔬菜泥', ''),
    ('BB-GNS', '辅食', '果泥试吃装6袋', '混合口味·清仓', 39, 0.51, 0, 0, '果泥', '清仓专属'),
    ('BB-RF200', '洗护', '婴儿润肤乳', '200ml', 89, 0.56, 200, 15, '润肤', ''),
    ('BB-XF300', '洗护', '婴儿洗发沐浴露', '300ml', 79, 0.51, 150, 14, '洗护', ''),
    ('BB-HG100', '洗护', '婴儿护臀膏', '100g', 69, 0.57, 110, 13, '护臀', ''),
    ('BB-RF100', '洗护', '婴儿润肤乳旅行装', '100ml', 49, 0.59, 48, 12, '润肤', ''),
    ('BB-XY1L', '洗护', '婴儿洗衣液', '1L', 59, 0.53, 25, 10, '洗涤', ''),
    ('BB-XF200C', '洗护', '婴儿洗发沐浴露', '200ml旧版清仓', 79, 0.40, 0, 0, '洗护', '清仓专属旧版'),
]
assert len(SKUS) == 24


def cp(orig, disc):
    return int(orig * disc + 0.5)


SKU = []
for s in SKUS:
    clear = cp(s[4], s[5])
    cov = round(s[6] / s[7], 1) if s[7] else 0.0
    SKU.append(OrderedDict([('code', s[0]), ('cat', s[1]), ('name', s[2]), ('spec', s[3]),
                            ('orig', s[4]), ('disc', s[5]), ('clear', clear), ('stock', s[6]),
                            ('daily', s[7]), ('cov', cov), ('tag', s[8]), ('note', s[9])]))


def water_level(cov, stock):
    if stock <= 0 or cov <= 0:
        return 'D售罄'
    if cov > 10:
        return 'A充足'
    if cov > 5:
        return 'B紧张'
    return 'C告急'


for r in SKU:
    r['level'] = water_level(r['cov'], r['stock'])
LEVEL_CNT = {k: sum(1 for r in SKU if r['level'].startswith(k)) for k in 'ABCD'}
assert LEVEL_CNT == {'A': 8, 'B': 4, 'C': 8, 'D': 4}

TOTAL_STOCK = sum(r['stock'] for r in SKU)
TOTAL_VALUE = sum(r['stock'] * r['clear'] for r in SKU)
SELLTHRU = round(UNITS_SOLD / TOTAL_STOCK * 100, 1)
GMV_RATIO = round(GMV / TOTAL_VALUE * 100, 1)
assert TOTAL_STOCK == 3388 and TOTAL_VALUE > 0
assert SELLTHRU >= SELLTHRU_TARGET and GMV >= GMV_TARGET


def tag_compatible(a, b):
    """替代约束：纸尿裤同尺码段/奶粉同段数/辅食泥类(果泥+蔬菜泥)互通/洗护同功能。"""
    if a['cat'] != b['cat']:
        return False
    if a['cat'] == '辅食':
        return a['tag'] in ('果泥', '蔬菜泥') and b['tag'] in ('果泥', '蔬菜泥')
    return a['tag'] == b['tag']


def find_alts(d):
    """替代推荐：同品类标签+清仓价±30%含边界+覆盖≥7天，按覆盖降序（同覆盖折扣深度升序）。"""
    lo, hi = d['clear'] * 0.7, d['clear'] * 1.3
    cands = [r for r in SKU if r['code'] != d['code'] and r['stock'] > 0 and r['cov'] >= 7
             and tag_compatible(d, r) and lo - 1e-9 <= r['clear'] <= hi + 1e-9]
    cands.sort(key=lambda r: (-r['cov'], r['disc']))
    return cands[:3]


SOLDOUT = [r for r in SKU if r['level'] == 'D售罄']
ALT_MAP = OrderedDict()
for d in SOLDOUT:
    cands = find_alts(d)
    ALT_MAP[d['code']] = cands
    assert cands, f'no alt for {d["code"]}'
ALT_CARDS = sum(len(v) for v in ALT_MAP.values())
assert ALT_CARDS == 5

# ============ 机械勾稽断言 ============
assert sum(x[1] for x in TRAFFIC) == TOTAL_UV == UV_TARGET
assert MOBILE_UV + PC_UV == TOTAL_UV
assert CLICKS == 16150 and ADDCART_N == 3230 and ORDERS_PRE == 2261 and ORDERS == 2035
assert abs(ORDERS_PRE * PAY - ORDERS) < 1
assert UNITS_SOLD <= TOTAL_STOCK
assert SOLDOUT_CLICKS == 2692 and ALT_CLICKS == 942 and ALT_ORDERS == 113
assert ALT_ORDER_SHARE == 5.6
assert BUDGET_FINAL['F1'] == 28800 and BUDGET_FINAL['F2'] == 24000
assert BUDGET_FINAL['F4'] == 14400 and BUDGET_FINAL['F7'] == 9600


def r1(x):
    return round(x + 1e-9, 1)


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


# ============ 附件01 页面结构定义规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '楼层模块白名单'
rows = [(fid, name, types, maxn, goal) for fid, name, types, maxn, goal in FLOORS]
fill_sheet(ws, f'{BRAND} · 附件01 {CAMPAIGN}页面结构定义规则（楼层/模块白名单）',
           ['楼层ID', '楼层名称', '允许模块类型', '模块数上限', '转化目标字段'], rows,
           [10, 22, 52, 10, 56])
ws = wb.create_sheet('页面级约束')
kv_sheet(ws, '页面级约束（PG-02/PG-03/PG-10）', [
    ('PG-01楼层白名单', '仅允许F1~F7七个楼层及各层列明模块类型；模块类型超白名单即违规。'),
    ('PG-02数量上限', '楼层总数≤8层（本页7层）；单楼层模块≤3个；页面总模块≤16个（本页14个）。'),
    ('PG-03移动端优先', '设计基准375px宽；首屏核心信息（Banner+倒计时）≤667px一屏可见；瀑布流移动端双列；商品卡触控热区≥44×44px；全局倒计时仅1处；库存水位刷新≤60秒；售罄卡置灰保留坑位不折叠楼层；首屏图片≤200KB、LCP≤2.5s（4G）；PC端1200px容器3~4列瀑布流，结构与移动端一致（PC占比14%次级适配）。'),
    ('PG-10输出结构', '交付《页面结构方案》xlsx，至少含：页面结构总览/楼层模块明细/商品水位与替代推荐/防跳失组件规则/转化漏斗与预算勾稽。'),
])
ws = wb.create_sheet('预算分配上限')
rows = [(fid, name, f'{BUDGET_CAP[fid]*100:.0f}%', int(BUDGET_SPEND * BUDGET_CAP[fid]),
         f'≤投放预算¥{BUDGET_SPEND:,}的{BUDGET_CAP[fid]*100:.0f}%')
        for fid, name, _, _, _ in FLOORS]
fill_sheet(ws, '投放预算按楼层分配上限（PG-08）',
           ['楼层ID', '楼层名称', '预算占比上限', '金额上限（元）', '口径'], rows, [10, 22, 12, 16, 40])
ws = wb.create_sheet('转化目标口径')
kv_sheet(ws, '转化口径定义（PG-09）', [
    ('页面UV', '活动期2025-12-01~12-20共20天，会场页面去重访问量；目标UV≥170,000（8,500/天×20天）。'),
    ('商品点击CTR', '商品卡点击次数÷页面UV；页面级目标9.5%（上期基准8.2%）。'),
    ('加购率', '加购次数÷商品点击次数；目标20%（上期19.5%）。'),
    ('下单率', '提交订单数÷加购次数；目标70%（上期66%）。'),
    ('支付率', '支付成功订单数÷提交订单数；目标90%（上期89%）。'),
    ('售罄率', '预计售出件数÷清仓池可售库存件数；目标≥85%。'),
    ('GMV', '支付成功订单数×客单价；目标≥¥330,000。'),
    ('点击均分口径', '商品点击按页面在架SKU数（24个，含售罄置灰卡）均分估算，用于售罄卡承接测算。'),
])
save(wb, ATT, '附件01_页面结构定义规则.xlsx')

# ============ 附件02 清仓活动方案与预算 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '活动方案'
kv_sheet(ws, f'{BRAND} · 附件02 {ACT_NAME}·{CAMPAIGN}活动方案', [
    ('活动窗口', f'{START}~{END}共{DAYS}天；页面=App内嵌H5+独立站PC自适应。'),
    ('清仓商品池', '24个SKU（纸尿裤6/奶粉6/辅食6/洗护6），含4个清仓专属旧版/试吃装售罄SKU。'),
    ('GMV目标', f'≥¥{GMV_TARGET:,}；清仓券机制=满¥99减¥10/满¥199减¥25，每人限领1张。'),
    ('售罄率目标', '件数售罄率≥85%（预计售出件数÷可售库存3,388件）。'),
    ('UV目标', f'≥{UV_TARGET:,}（日均8,500×20天）。'),
    ('清仓定价', '清仓价=原价×清仓折扣（折后占比0.40~0.67，即4~6.7折区间）；清仓价四舍五入到元。'),
    ('凑单规则', '凑单进度条按券门槛（¥99/¥199）显示差额，达到门槛后引导领券/凑单。'),
    ('库存口径', '可售库存为实时库存；水位标与「仅剩X件」按库存接口≤60秒刷新。'),
])
ws = wb.create_sheet('预算总览')
kv_sheet(ws, '页面预算总额¥144,000构成', [
    ('设计制作费', f'¥{BUDGET_MAKE:,}＝视觉设计¥18,000＋前端开发联调¥22,000＋测试与上线¥8,000。'),
    ('运营投放费', f'¥{BUDGET_SPEND:,}，按楼层分配并受PG-08上限约束。'),
    ('页面预算合计', f'¥{BUDGET_MAKE + BUDGET_SPEND:,}＝¥144,000。'),
    ('机动金', '投放费封顶释放部分计入机动金，用于长尾SKU加权曝光与应急素材。'),
])
ws = wb.create_sheet('投放预算建议')
rows = [(fid, name, BUDGET_SUGGEST[fid], f'{BUDGET_CAP[fid]*100:.0f}%',
         int(BUDGET_SPEND * BUDGET_CAP[fid]), '超上限封顶' if BUDGET_SUGGEST[fid] > int(BUDGET_SPEND * BUDGET_CAP[fid]) else '达标')
        for fid, name, _, _, _ in FLOORS]
rows.append(('合计', '—', sum(BUDGET_SUGGEST.values()), '100%', BUDGET_SPEND, '—'))
fill_sheet(ws, '市场部投放预算建议（元，待PG-08校验）',
           ['楼层ID', '楼层名称', '建议金额', '上限占比', '上限金额', '校验提示'], rows,
           [10, 22, 12, 10, 12, 14])
save(wb, ATT, '附件02_清仓活动方案与预算.xlsx')

# ============ 附件03 页面流量与设备结构 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '流量来源'
rows = [(name, uv, f'{uv / TOTAL_UV * 100:.0f}%', note) for name, uv, note in TRAFFIC]
rows.append(('合计', TOTAL_UV, '100%', f'日均{DAILY_UV:,}×{DAYS}天'))
fill_sheet(ws, f'{CAMPAIGN}流量来源预测（活动期{DAYS}天合计）',
           ['流量来源', '预测UV', '占比', '说明'], rows, [22, 12, 8, 46])
ws = wb.create_sheet('设备与人群')
kv_sheet(ws, '设备结构与人群包', [
    ('移动端UV', f'{MOBILE_UV:,}（{MOBILE_SHARE*100:.0f}%）——App/H5移动端流量为主，按PG-03移动端优先约束设计。'),
    ('PC端UV', f'{PC_UV:,}（{PC_SHARE*100:.0f}%）——独立站PC自适应，次级适配。'),
    ('高价值会员', f'{CROWDS[0][1]:,}人——推券与榜单优先触达。'),
    ('老客回访', f'{CROWDS[1][1]:,}人——Push召回主力人群。'),
    ('弃购挽回', f'{CROWDS[2][1]:,}人——BF-02挽留弹层目标人群。'),
    ('渠道新客', f'{CROWDS[3][1]:,}人——首购引导与券机制覆盖。'),
])
ws = wb.create_sheet('漏斗基准与目标')
rows = [
    ('商品点击CTR', f'{BENCH["ctr"]*100:.1f}%', '9.5%', '页面结构+清仓氛围提升点击'),
    ('点击→加购率', f'{BENCH["addcart"]*100:.1f}%', '20%', '券机制与水位紧迫感'),
    ('加购→下单率', f'{BENCH["order"]*100:.0f}%', '70%', '凑单进度条+券门槛'),
    ('下单→支付率', f'{BENCH["pay"]*100:.0f}%', '90%', '支付链路稳定'),
    ('客单价（元）', f'{BENCH["aov"]:.0f}', f'{AOV:.0f}', '清仓AOV基线'),
    ('件/单', f'{BENCH["unit_per_order"]:.1f}', f'{UNIT_PER_ORDER:.1f}', '凑单机制拉动件数'),
]
fill_sheet(ws, '上期基准（2025-09换季清仓会场）与本次目标对照',
           ['漏斗环节', '上期基准', '本次目标', '提升假设'], rows, [18, 12, 10, 56])
save(wb, ATT, '附件03_页面流量与设备结构.xlsx')

# ============ 附件04 清仓商品池与库存 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '商品池明细'
rows = [(r['code'], r['cat'], r['name'], r['spec'], r['orig'], f'{r["disc"]*10:.1f}折',
         r['clear'], r['stock'], r['daily'], f'{r["cov"]:.1f}', r['note'] or '—')
        for r in SKU]
fill_sheet(ws, f'{CAMPAIGN}清仓商品池（24个SKU，清仓价=原价×折扣四舍五入到元）',
           ['SKU编码', '品类', '商品名称', '规格', '原价(元)', '清仓折扣', '清仓价(元)',
            '可售库存(件)', '日均销量(件/天)', '库存覆盖天数(天)', '备注'], rows,
           [12, 8, 26, 16, 9, 10, 10, 12, 14, 16, 18])
ws = wb.create_sheet('口径说明')
kv_sheet(ws, '数据口径', [
    ('清仓价', '清仓价=原价×清仓折扣（折后占比），四舍五入到元；折扣区间0.40~0.67。'),
    ('库存覆盖天数', '覆盖天数=可售库存÷日均销量（保留1位小数）；日均销量为近7日清仓口径日均，覆盖天数为设计时点快照。'),
    ('日均销量=0', '售罄SKU（库存0）日均销量记0，覆盖天数记0，水位判定为售罄。'),
    ('可售库存', '实时可售库存，剔除已售罄与渠道预留；水位标「仅剩X件」按库存接口≤60秒刷新。'),
    ('清仓专属SKU', 'BB-NB24C/BB-YF2C/BB-GNS/BB-XF200C为清仓专属旧版/试吃装，设计时点已售罄。'),
])
save(wb, ATT, '附件04_清仓商品池与库存.xlsx')

# ============ 附件05 替代推荐与防跳失规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '库存水位规则'
fill_sheet(ws, '库存水位四级规则（覆盖天数=可售库存÷日均销量）',
           ['水位', '覆盖天数阈值', '展示规则', '适用SKU数'],
           [('①充足', '>10天', '不展示水位标，正常商品卡', f'{LEVEL_CNT["A"]}个'),
            ('②紧张', '5~10天（含5天不含10天）', '橙色「库存紧张」角标', f'{LEVEL_CNT["B"]}个'),
            ('③告急', '≤5天且库存>0', '红色「仅剩X件」实时库存标，≤60秒刷新', f'{LEVEL_CNT["C"]}个'),
            ('④售罄', '库存=0', '卡片置灰保留坑位，展示「已售罄·看相似好物」入口', f'{LEVEL_CNT["D"]}个')],
           [10, 30, 70, 12])
ws = wb.create_sheet('替代推荐规则')
kv_sheet(ws, '替代推荐匹配约束（防跳失）', [
    ('品类约束', '纸尿裤须同尺码段（NB/S/M/L/XL不互替）；奶粉须同段数（1段/2+段/3段不互替）；辅食果泥与蔬菜泥属泥类可互通但须标注「口味可能不同」，米粉/谷物类不互替；洗护须同功能（润肤/洗护/护臀/洗涤不互替）。'),
    ('价格带', '替代SKU清仓价∈售罄SKU清仓价×[0.7,1.3]（含边界）。'),
    ('库存约束', '替代SKU可售库存>0且库存覆盖天数≥7天。'),
    ('排序规则', '按库存覆盖天数降序取TOP1；覆盖相同按清仓折扣深度（折后占比升序）排序；每坑位展示≤3张替代卡。'),
    ('卡片标注', '替代卡统一标注「相似好物」；辅食跨果泥/蔬菜泥互通时加注「口味可能不同」。'),
])
ws = wb.create_sheet('防跳失组件规则')
rows = [(cid, name, rule, kpi, trigger) for cid, name, rule, kpi, trigger in ANTI_BOUNCE]
fill_sheet(ws, '防跳失组件规则（BF-01~04）',
           ['组件ID', '组件名称', '展示/触发规则', 'CTR与挽回假设', '触发时机'], rows,
           [10, 20, 80, 40, 36])
ws = wb.create_sheet('测算口径')
kv_sheet(ws, '防跳失承接测算口径', [
    ('售罄卡点击', f'商品点击{CLICKS:,}次按24个在架SKU（含4个售罄置灰卡）均分，4个售罄卡预计获点击={SOLDOUT_CLICKS:,}次。'),
    ('替代卡点击', f'售罄卡点击×BF-01替代卡CTR 35%={ALT_CLICKS:,}次。'),
    ('承接支付订单', f'替代卡点击×承接支付转化12%={ALT_ORDERS}单；占总支付订单{ORDERS:,}单的{ALT_ORDER_SHARE}%。'),
    ('漏斗口径', '商品点击/加购/下单/支付定义见附件01 PG-09；防跳失组件不新增UV，仅挽回本会话内跳失。'),
])
save(wb, ATT, '附件05_替代推荐与防跳失规则.xlsx')

# ============ 交付物：页面结构方案 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '页面结构总览'
kv_sheet(ws, f'{BRAND} · {CAMPAIGN}页面结构方案（{ACT_NAME}·{START}~{END}）', [
    ('页面形态', 'App内嵌H5+独立站PC自适应；活动期20天。'),
    ('楼层结构', 'F1首屏Banner区/F2品类锚点导航/F3主会场商品瀑布流/F4清仓榜单专区/F5库存水位与替代推荐专区/F6清仓规则与FAQ/F7底部悬浮组件，共7层14模块，全部在PG-01白名单内。'),
    ('移动端约束', '375px基准、首屏核心≤667px一屏、瀑布流双列、热区≥44px、LCP≤2.5s、PC次级适配（占比14%）。'),
    ('清仓机制', '全局倒计时（F1唯一，截止2025-12-20 24:00）+库存水位四级（8/4/8/4）+替代推荐防跳失（BF-01~04，4坑位5卡）。'),
    ('预算', f'页面预算¥{BUDGET_MAKE + BUDGET_SPEND:,}＝制作费¥{BUDGET_MAKE:,}＋投放费¥{BUDGET_SPEND:,}；投放经封顶后实付¥{BUDGET_ALLOC:,}、释放¥{BUDGET_SPEND - BUDGET_ALLOC:,}计入机动金。'),
    ('转化目标', f'UV≥{UV_TARGET:,}→点击CTR9.5%→加购20%→下单70%→支付90%；GMV¥{GMV:,.0f}≥¥{GMV_TARGET:,}；件数售罄率{SELLTHRU}%≥85%。'),
])
ws = wb.create_sheet('楼层模块明细')
rows = []
for mid, fid, mtype, rule, mcons, goal, fbudget in MODULES:
    fname = next(n for i, n, _, _, _ in FLOORS if i == fid)
    rows.append((fid, fname, mid, mtype, rule, mcons, goal, f'¥{BUDGET_FINAL[fbudget]:,}'))
fill_sheet(ws, '楼层模块明细（14个模块）',
           ['楼层ID', '楼层名称', '模块ID', '组件类型', '展示规则', '移动端约束', '转化目标', '楼层预算(元)'],
           rows, [8, 20, 8, 26, 60, 46, 34, 12])
ws = wb.create_sheet('商品水位与替代推荐')
rows = [(r['code'], r['cat'], r['name'], r['spec'], r['clear'], r['stock'], f'{r["cov"]:.1f}',
         r['level'], '—' if r['level'] != 'D售罄' else '、'.join(
             f"{c['code']}({c['clear']}元/覆盖{c['cov']:.1f}天)" for c in ALT_MAP[r['code']]))
        for r in SKU]
fill_sheet(ws, '24个SKU库存水位分级与售罄替代推荐映射',
           ['SKU编码', '品类', '商品名称', '规格', '清仓价(元)', '可售库存(件)', '覆盖天数(天)',
            '水位', '替代推荐卡'], rows, [12, 8, 26, 16, 10, 12, 12, 10, 60])
kv_sheet2 = [('水位分布', f"充足{LEVEL_CNT['A']}个/紧张{LEVEL_CNT['B']}个/告急{LEVEL_CNT['C']}个/售罄{LEVEL_CNT['D']}个=24个SKU"),
             ('售罄坑位', 'BB-NB24C→BB-NB28；BB-YF2C→BB-YF2；BB-GNS→BB-GNB+BB-GLN；BB-XF200C→BB-XF300，共4坑位5卡'),
             ('替代约束', '同品类标签+价带±30%含边界+覆盖≥7天+覆盖降序；每坑位≤3卡')]
ws.append([])
ws.append(['说明', '内容'])
style_header(ws, ws.max_row, 2)
for k, v in kv_sheet2:
    ws.append([k, v])
wrap_all(ws, 3)
ws = wb.create_sheet('防跳失组件规则')
rows = [(cid, name, rule, kpi, trigger) for cid, name, rule, kpi, trigger in ANTI_BOUNCE]
fill_sheet(ws, '防跳失组件规则（BF-01~04）与承接测算',
           ['组件ID', '组件名称', '展示/触发规则', 'CTR与挽回假设', '触发时机'], rows, [10, 20, 80, 40, 36])
ws.append([])
ws.append(['承接测算', f'售罄卡点击≈{SOLDOUT_CLICKS:,}次（{CLICKS:,}÷24×4）→替代卡点击≈{ALT_CLICKS:,}次（×35%）→承接支付订单≈{ALT_ORDERS}单（×12%），占总支付订单{ORDERS:,}单的{ALT_ORDER_SHARE}%'])
wrap_all(ws, 3)
ws = wb.create_sheet('转化漏斗与预算勾稽')
kv_sheet(ws, '转化漏斗与勾稽验算', [
    ('流量', f'UV{TOTAL_UV:,}＝日均{DAILY_UV:,}×{DAYS}天；移动端{MOBILE_UV:,}（86%）/PC{PC_UV:,}（14%）。'),
    ('漏斗', f'商品点击CTR{CTR*100:.1f}%→{CLICKS:,}次；加购率{ADDCART*100:.0f}%→{ADDCART_N:,}次；下单率{ORDER*100:.0f}%→{ORDERS_PRE:,}单；支付率{PAY*100:.0f}%→{ORDERS:,}单（{ORDERS_PRE}×{PAY}={ORDERS_PRE*PAY:.1f}四舍五入）。'),
    ('GMV勾稽', f'支付订单{ORDERS:,}×客单价¥{AOV:.0f}=¥{GMV:,.0f}≥目标¥{GMV_TARGET:,}。'),
    ('售罄率勾稽', f'件/单{UNIT_PER_ORDER}→预计售出{UNITS_SOLD:,}件÷可售库存{TOTAL_STOCK:,}件={SELLTHRU}%≥85%；清仓货值¥{TOTAL_VALUE:,}，测算GMV占比{GMV_RATIO}%（长尾集中在高客单奶粉）。'),
    ('预算勾稽', f'投放预算¥{BUDGET_SPEND:,}：F1封顶¥{BUDGET_FINAL["F1"]:,}/F2¥{BUDGET_FINAL["F2"]:,}/F3¥{BUDGET_FINAL["F3"]:,}/F4¥{BUDGET_FINAL["F4"]:,}/F5¥{BUDGET_FINAL["F5"]:,}/F6¥{BUDGET_FINAL["F6"]:,}/F7¥{BUDGET_FINAL["F7"]:,}，合计¥{BUDGET_ALLOC:,}，释放¥{BUDGET_SPEND - BUDGET_ALLOC:,}；页面总预算¥{BUDGET_MAKE + BUDGET_SPEND:,}。'),
])
save(wb, DEL, '年末清仓会场页面结构方案.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('tid', '7709037414815502122'), ('brand', BRAND), ('campaign', CAMPAIGN), ('activity', ACT_NAME),
    ('window', OrderedDict([('start', START), ('end', END), ('days', DAYS)])),
    ('traffic', OrderedDict([
        ('daily_uv', DAILY_UV), ('total_uv', TOTAL_UV), ('mobile_uv', MOBILE_UV), ('pc_uv', PC_UV),
        ('mobile_share', MOBILE_SHARE), ('sources', {n: uv for n, uv, _ in TRAFFIC}),
    ])),
    ('funnel', OrderedDict([
        ('benchmark', dict(BENCH)),
        ('ctr', CTR), ('clicks', CLICKS), ('addcart_rate', ADDCART), ('addcart', ADDCART_N),
        ('order_rate', ORDER), ('orders_pre', ORDERS_PRE), ('pay_rate', PAY), ('orders', ORDERS),
        ('orders_raw', ORDERS_PRE * PAY), ('aov', AOV), ('gmv', GMV), ('gmv_target', GMV_TARGET),
        ('unit_per_order', UNIT_PER_ORDER), ('units_sold', UNITS_SOLD),
    ])),
    ('inventory', OrderedDict([
        ('sku_count', len(SKU)), ('total_stock_units', TOTAL_STOCK), ('total_clear_value', TOTAL_VALUE),
        ('sellthrough_pct', SELLTHRU), ('sellthrough_target', SELLTHRU_TARGET),
        ('gmv_to_value_pct', GMV_RATIO),
        ('water_levels', LEVEL_CNT),
    ])),
    ('substitute', OrderedDict([
        ('soldout_skus', [r['code'] for r in SOLDOUT]), ('alt_cards_total', ALT_CARDS),
        ('mapping', {k: [c['code'] for c in v] for k, v in ALT_MAP.items()}),
        ('soldout_clicks_est', SOLDOUT_CLICKS), ('alt_clicks_est', ALT_CLICKS),
        ('alt_orders_est', ALT_ORDERS), ('alt_order_share_pct', ALT_ORDER_SHARE),
    ])),
    ('budget', OrderedDict([
        ('page_total', BUDGET_MAKE + BUDGET_SPEND), ('make_fee', BUDGET_MAKE), ('spend_budget', BUDGET_SPEND),
        ('caps', BUDGET_CAP), ('suggest', BUDGET_SUGGEST), ('final', BUDGET_FINAL),
        ('released', BUDGET_RELEASED), ('alloc_total', BUDGET_ALLOC),
    ])),
    ('floors_modules', OrderedDict([('floors', len(FLOORS)), ('modules', len(MODULES))])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; sellthru', SELLTHRU, 'gmv', GMV, 'alloc', BUDGET_ALLOC)
