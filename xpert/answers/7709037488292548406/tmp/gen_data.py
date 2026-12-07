#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037488292548406 复盘店铺目标差异（P1 meta_hit=true）
# 场景：棉朵BloomBaby 2026年618大促未达复盘；流量/转化/客单三层漏斗差异归因。
# 主线：渠道漏斗链式分解 + 品类量价拆解 + 费用ROI/售罄率/退款健康核验。
import json
import os
import sys
from datetime import date, timedelta
from decimal import Decimal, getcontext

import openpyxl

getcontext().prec = 28

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037488292548406'
CENT = Decimal('0.01')
ZERO = Decimal('0')
WINDOW_START = date(2026, 5, 25)
WINDOW_END = date(2026, 6, 20)
REVIEW_TIME = '2026-06-22 10:00'


def D(x):
    return Decimal(str(x))


def q2(x):
    return D(x).quantize(CENT)


def f2(x):
    return float(q2(x))


def f4(x):
    return float(D(x).quantize(Decimal('0.0001')))


def r1(x):
    return float(D(x).quantize(Decimal('0.1')))


def money_text(x):
    return f'{q2(x):,.2f}'


def num(v):
    if isinstance(v, Decimal):
        return float(v)
    return v


def write_block(ws, title, headers, rows, widths=None, start_row=1):
    ws.cell(row=start_row, column=1, value=title)
    ws.cell(row=start_row, column=1).font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=len(headers))
    hr = start_row + 1
    for c, h in enumerate(headers, 1):
        ws.cell(row=hr, column=c, value=h)
    style_header(ws, hr, len(headers))
    for r, row in enumerate(rows, hr + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=num(v))
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    return hr + len(rows) + 2


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


# ============ 输入事实：渠道目标与实际 ============
CHANNELS = [
    {
        'channel': '天猫旗舰店', 'short': '天猫',
        'target_uv': 420000, 'target_orders': 19200, 'target_gmv': D('1584000'),
        'actual_uv': 405000, 'actual_orders': 16200, 'actual_gmv': D('1279800'),
        'refund_cap_pct': D('4.5'), 'refund_orders': 810,
        'planned_spend': D('210000'), 'actual_spend': D('198000'),
    },
    {
        'channel': '京东自营', 'short': '京东',
        'target_uv': 250000, 'target_orders': 9500, 'target_gmv': D('931000'),
        'actual_uv': 246000, 'actual_orders': 8700, 'actual_gmv': D('861300'),
        'refund_cap_pct': D('4.2'), 'refund_orders': 348,
        'planned_spend': D('120000'), 'actual_spend': D('116000'),
    },
    {
        'channel': '抖音旗舰店', 'short': '抖音',
        'target_uv': 610000, 'target_orders': 13200, 'target_gmv': D('726000'),
        'actual_uv': 560000, 'actual_orders': 11100, 'actual_gmv': D('577200'),
        'refund_cap_pct': D('5.5'), 'refund_orders': 777,
        'planned_spend': D('180000'), 'actual_spend': D('150000'),
    },
    {
        'channel': '微信小程序', 'short': '小程序',
        'target_uv': 105000, 'target_orders': 5250, 'target_gmv': D('399000'),
        'actual_uv': 116000, 'actual_orders': 6300, 'actual_gmv': D('466200'),
        'refund_cap_pct': D('4.0'), 'refund_orders': 189,
        'planned_spend': D('45000'), 'actual_spend': D('58000'),
    },
    {
        'channel': '线下门店O2O', 'short': '门店O2O',
        'target_uv': 76000, 'target_orders': 3040, 'target_gmv': D('291840'),
        'actual_uv': 72000, 'actual_orders': 2650, 'actual_gmv': D('249100'),
        'refund_cap_pct': D('4.5'), 'refund_orders': 106,
        'planned_spend': D('30000'), 'actual_spend': D('27000'),
    },
]

# 目标/实际流量来源分解。每渠道合计必须等于渠道UV。
TRAFFIC_TARGET = {
    '天猫旗舰店': [('付费推广', 150000), ('平台搜索', 120000), ('平台推荐', 90000), ('会员私域引流', 60000)],
    '京东自营': [('付费推广', 100000), ('平台搜索', 80000), ('平台推荐', 45000), ('会员私域引流', 25000)],
    '抖音旗舰店': [('付费千川', 280000), ('短视频自然流量', 170000), ('直播自然流量', 110000), ('商城搜索', 50000)],
    '微信小程序': [('社群', 42000), ('公众号', 25000), ('会员召回', 25000), ('门店导购', 13000)],
    '线下门店O2O': [('门店扫码', 30000), ('本地生活平台', 20000), ('社群', 14000), ('导购企业微信', 12000)],
}
TRAFFIC_ACTUAL = {
    '天猫旗舰店': [('付费推广', 142000), ('平台搜索', 108000), ('平台推荐', 92000), ('会员私域引流', 63000)],
    '京东自营': [('付费推广', 98000), ('平台搜索', 78000), ('平台推荐', 44000), ('会员私域引流', 26000)],
    '抖音旗舰店': [('付费千川', 235000), ('短视频自然流量', 168000), ('直播自然流量', 112000), ('商城搜索', 45000)],
    '微信小程序': [('社群', 49000), ('公众号', 24000), ('会员召回', 30000), ('门店导购', 13000)],
    '线下门店O2O': [('门店扫码', 28000), ('本地生活平台', 16000), ('社群', 15000), ('导购企业微信', 13000)],
}

# ============ 输入事实：品类量价与库存 ============
# 字段：品类、目标销量、目标销售额、实际销量、实际销售额、目标可供库存、实际可供库存。
CATEGORIES = [
    {'category': '纸尿裤', 'target_units': 26000, 'target_gmv': D('1599000'), 'actual_units': 24000, 'actual_gmv': D('1444800'), 'target_available': 28500, 'actual_available': 27000},
    {'category': '奶粉', 'target_units': 7800, 'target_gmv': D('979680'), 'actual_units': 6900, 'actual_gmv': D('864570'), 'target_available': 8600, 'actual_available': 7500},
    {'category': '辅食', 'target_units': 11000, 'target_gmv': D('440000'), 'actual_units': 10600, 'actual_gmv': D('396440'), 'target_available': 12000, 'actual_available': 11200},
    {'category': '洗护', 'target_units': 8000, 'target_gmv': D('350000'), 'actual_units': 7100, 'actual_gmv': D('309915'), 'target_available': 8700, 'actual_available': 8000},
    {'category': '玩具', 'target_units': 4200, 'target_gmv': D('299880'), 'actual_units': 3900, 'actual_gmv': D('269880'), 'target_available': 4800, 'actual_available': 4500},
    {'category': '出行装备', 'target_units': 1200, 'target_gmv': D('263280'), 'actual_units': 1000, 'actual_gmv': D('147995'), 'target_available': 1350, 'actual_available': 1060},
]

# ============ 输入事实：活动日历与运营事件 ============
CALENDAR_STAGES = [
    ('2026-05-25~2026-05-30', '预售蓄水期', '全渠道', '会员预约、加购、预售定金、纸尿裤/奶粉核心套组种草', '形成开门红加购池；会员召回名单分层'),
    ('2026-05-31~2026-06-02', '开门红', '天猫/京东/小程序/门店O2O', '跨店满减、会员券、奶粉品类日预热', '承接预售转化，验证券规则和库存深度'),
    ('2026-06-03~2026-06-09', '品类轮动期', '京东/抖音/小程序', '奶粉品类日、洗护囤货日、抖音短视频种草', '维持客单价并测试内容素材'),
    ('2026-06-10~2026-06-14', '中腰品类冲刺', '全渠道', '辅食会员日、玩具儿童节返场、出行装备补货', '修复中腰品类动销和出行装备断码'),
    ('2026-06-15~2026-06-18', '高潮期', '全渠道', '618峰值爆发、直播冲刺、私域会员召回、门店即时零售', '冲刺GMV峰值，控制券叠加和退款风险'),
    ('2026-06-19~2026-06-20', '返场期', '全渠道', '返场券、尾款提醒、库存清理、售后挽留', '承接遗漏需求，复盘素材与库存缺口'),
]

EVENTS = [
    ('EV-01', '2026-05-25 10:00', '全渠道', '全品类', '预售蓄水启动', '会员预约与加购分层名单建立；小程序会员召回计划进入待执行池', '流量/转化', '附件04活动日历'),
    ('EV-02', '2026-06-01 20:00', '天猫旗舰店', '纸尿裤', '券规则展示不一致', '店铺满599-80与平台满600-100的叠加口径在详情页展示不一致，客服咨询激增；部分高意向用户延迟下单', '转化率/退款率', '客服工单与详情页版本记录'),
    ('EV-03', '2026-06-03 00:00', '京东自营', '奶粉', '奶粉品类日高价组合上线', '2段/3段奶粉高客单组合占比提升，京东AOV高于目标但转化率低于目标', '客单价/转化率', '京东品类日排期'),
    ('EV-04', '2026-06-07 18:00', '抖音旗舰店', '全品类', '千川预算节奏收缩', '千川计划预算由180,000元降至150,000元；付费千川UV由目标280,000降至235,000，减少45,000UV', '流量', '千川账户日报'),
    ('EV-05', '2026-06-10 10:00', '全渠道', '辅食', '辅食低价组合占比上升', '辅食会员日低价试吃装成交占比上升，实际均价37.40元低于目标40.00元', '均价/客单价', '品类销售明细'),
    ('EV-06', '2026-06-12 09:30', '天猫/京东/门店O2O', '出行装备', '安全座椅补货延误', '两款高客单安全座椅华东仓补货延误；出行装备实际可供库存1,060件低于目标1,350件，实际均价147.9950元低于目标219.4000元', '销量/均价/转化', 'WMS到货与缺货日志'),
    ('EV-07', '2026-06-15 09:00', '微信小程序', '全品类', '会员召回加投', '私域会员召回加投13,000元；小程序UV达到116,000，高于目标105,000', '流量/转化', '私域投放日报'),
    ('EV-08', '2026-06-18 20:00', '天猫旗舰店', '纸尿裤', '高潮期券叠加拉低均价', '高潮期纸尿裤多件装券叠加成交占比上升；纸尿裤实际均价60.20元低于目标61.50元', '均价/客单价', '价格带成交明细'),
    ('EV-09', '2026-06-18 22:00', '抖音旗舰店', '全品类', '直播转化不及预期', '高潮期直播间承接话术与券后价说明不一致，抖音退款订单777单、退款率7.0%超过5.5%上限', '转化率/退款率', '直播复盘与售后明细'),
    ('EV-10', '2026-06-19 10:00', '线下门店O2O', '出行装备/洗护', '返场即时零售履约受限', '部分门店出行装备断码，O2O访客72,000低于目标76,000，订单2,650低于目标3,040', '流量/转化', '门店库存快照'),
]

RULES = [
    ('FD-001', '复盘口径还原', '分析窗口固定为2026-05-25 00:00~2026-06-20 23:59；GMV为支付口径且不扣退款；订单为支付订单；CVR=支付订单/UV；AOV=支付GMV/支付订单。', '附件01/02渠道表', '统一目标与实际分母'),
    ('FD-002', '差异率与分级', '差异率=(实际-目标)/目标×100%；≥+5%为超额达成，>-5%且<+5%为达标区间，>-15%且≤-5%为轻微未达，≤-15%为显著未达。', '附件01目标、附件02实际', '渠道分级与行动优先级'),
    ('FD-003', 'GMV三因素链式分解', '按渠道执行：流量贡献=(实际UV-目标UV)×目标CVR×目标AOV；转化贡献=实际UV×(实际CVR-目标CVR)×目标AOV；客单贡献=实际UV×实际CVR×(实际AOV-目标AOV)。三项合计必须等于该渠道GMV差异。', '附件01/02渠道漏斗', '渠道级贡献额'),
    ('FD-004', '主因与贡献占比', '贡献占比=|单项贡献|/三项绝对值合计；最大项为主导因素；正负贡献并存时必须标注对冲。渠道级贡献加总作为总盘运营归因，另列总量直接分解作为结构敏感性校验。', 'FD-003结果', '主导因素、对冲关系'),
    ('FD-005', '品类量价拆解', '品类销售额=销量×均价；销量贡献=(实际销量-目标销量)×目标均价；均价贡献=实际销量×(实际均价-目标均价)；两项合计必须等于品类销售额差异。均价包含价格与商品结构混合效应。', '附件05品类量价表', '品类量价贡献额'),
    ('FD-006', '费用倒推闭环', '预算执行率=实际投放/计划投放；UV成本=投放费用/UV；ROI=GMV/投放费用。必须同时比较目标与实际，不得只报ROI。', '附件01/02/05费用表', '预算执行、UV成本、ROI'),
    ('FD-007', '库存售罄核验', '售罄率=销量/可供库存；实际可供库存低于目标且售罄率高于目标时，必须检查缺货/断码是否压制销量。', '附件05库存表', '库存约束判断'),
    ('FD-008', '退款健康核验', '退款率=退款订单/支付订单；与渠道退款率上限比较，超限渠道必须给出售后或质控行动。', '附件01上限、附件02退款订单', '超限渠道清单'),
    ('FD-009', '归因与行动', '显著未达渠道必须输出主因证据、责任动作、 owner、截止时间和复盘指标；超额渠道必须判断可持续性，不得线性外推。', '附件04事件日志+FD-003~008', '行动清单'),
    ('FD-010', '审计输出', '交付物必须包含复盘总览、渠道漏斗、GMV三因素分解、品类量价拆解、费用库存健康、归因行动、口径核验七部分。', '全部附件', '可审计复盘报告'),
]

# ============ 计算层 ============
def grade(rate_pct):
    if rate_pct >= D('5'):
        return '超额达成'
    if rate_pct > D('-5'):
        return '达标区间'
    if rate_pct > D('-15'):
        return '轻微未达'
    return '显著未达'


def enrich_channel(row):
    x = dict(row)
    x['target_cvr'] = D(x['target_orders']) / D(x['target_uv'])
    x['actual_cvr'] = D(x['actual_orders']) / D(x['actual_uv'])
    x['target_aov'] = x['target_gmv'] / D(x['target_orders'])
    x['actual_aov'] = x['actual_gmv'] / D(x['actual_orders'])
    x['gmv_diff'] = x['actual_gmv'] - x['target_gmv']
    x['gmv_rate_pct'] = x['gmv_diff'] / x['target_gmv'] * D('100')
    x['uv_diff'] = x['actual_uv'] - x['target_uv']
    x['uv_rate_pct'] = D(x['uv_diff']) / D(x['target_uv']) * D('100')
    x['order_diff'] = x['actual_orders'] - x['target_orders']
    x['order_rate_pct'] = D(x['order_diff']) / D(x['target_orders']) * D('100')
    x['cvr_rate_pct'] = (x['actual_cvr'] - x['target_cvr']) / x['target_cvr'] * D('100')
    x['aov_diff'] = x['actual_aov'] - x['target_aov']
    x['aov_rate_pct'] = (x['actual_aov'] - x['target_aov']) / x['target_aov'] * D('100')
    x['flow_contrib'] = (D(x['actual_uv']) - D(x['target_uv'])) * x['target_cvr'] * x['target_aov']
    x['conv_contrib'] = D(x['actual_uv']) * (x['actual_cvr'] - x['target_cvr']) * x['target_aov']
    x['aov_contrib'] = D(x['actual_uv']) * x['actual_cvr'] * (x['actual_aov'] - x['target_aov'])
    x['contrib_sum'] = x['flow_contrib'] + x['conv_contrib'] + x['aov_contrib']
    x['contrib_check'] = x['contrib_sum'] - x['gmv_diff']
    den = abs(x['flow_contrib']) + abs(x['conv_contrib']) + abs(x['aov_contrib'])
    x['flow_share_pct'] = abs(x['flow_contrib']) / den * D('100')
    x['conv_share_pct'] = abs(x['conv_contrib']) / den * D('100')
    x['aov_share_pct'] = abs(x['aov_contrib']) / den * D('100')
    shares = [('流量', abs(x['flow_contrib'])), ('转化', abs(x['conv_contrib'])), ('客单', abs(x['aov_contrib']))]
    x['primary_factor'] = max(shares, key=lambda z: z[1])[0]
    signs = {1 if v > 0 else -1 if v < 0 else 0 for v in [x['flow_contrib'], x['conv_contrib'], x['aov_contrib']]}
    x['has_offset'] = 1 in signs and -1 in signs
    x['grade'] = grade(x['gmv_rate_pct'])
    x['refund_rate_pct'] = D(x['refund_orders']) / D(x['actual_orders']) * D('100')
    x['refund_gap_pp'] = x['refund_rate_pct'] - x['refund_cap_pct']
    x['refund_exceed'] = x['refund_rate_pct'] > x['refund_cap_pct']
    x['budget_execution_pct'] = x['actual_spend'] / x['planned_spend'] * D('100')
    x['target_uv_cost'] = x['planned_spend'] / D(x['target_uv'])
    x['actual_uv_cost'] = x['actual_spend'] / D(x['actual_uv'])
    x['target_roi'] = x['target_gmv'] / x['planned_spend']
    x['actual_roi'] = x['actual_gmv'] / x['actual_spend']
    return x


CH = [enrich_channel(x) for x in CHANNELS]
for x in CH:
    assert abs(x['contrib_check']) < Decimal('0.000001'), (x['channel'], x['contrib_check'])
    assert sum(v for _, v in TRAFFIC_TARGET[x['channel']]) == x['target_uv']
    assert sum(v for _, v in TRAFFIC_ACTUAL[x['channel']]) == x['actual_uv']

TARGET_GMV = sum(x['target_gmv'] for x in CH)
ACTUAL_GMV = sum(x['actual_gmv'] for x in CH)
GMV_DIFF = ACTUAL_GMV - TARGET_GMV
GMV_RATE = GMV_DIFF / TARGET_GMV * D('100')
TARGET_UV = sum(x['target_uv'] for x in CH)
ACTUAL_UV = sum(x['actual_uv'] for x in CH)
TARGET_ORDERS = sum(x['target_orders'] for x in CH)
ACTUAL_ORDERS = sum(x['actual_orders'] for x in CH)
TARGET_CVR = D(TARGET_ORDERS) / D(TARGET_UV)
ACTUAL_CVR = D(ACTUAL_ORDERS) / D(ACTUAL_UV)
TARGET_AOV = TARGET_GMV / D(TARGET_ORDERS)
ACTUAL_AOV = ACTUAL_GMV / D(ACTUAL_ORDERS)
PLANNED_SPEND = sum(x['planned_spend'] for x in CH)
ACTUAL_SPEND = sum(x['actual_spend'] for x in CH)
REFUND_ORDERS = sum(x['refund_orders'] for x in CH)
REFUND_RATE = D(REFUND_ORDERS) / D(ACTUAL_ORDERS) * D('100')

FLOW_SUM = sum(x['flow_contrib'] for x in CH)
CONV_SUM = sum(x['conv_contrib'] for x in CH)
AOV_SUM = sum(x['aov_contrib'] for x in CH)
CONTRIB_SUM = FLOW_SUM + CONV_SUM + AOV_SUM
assert abs(CONTRIB_SUM - GMV_DIFF) < Decimal('0.000001')
CONTRIB_DEN = abs(FLOW_SUM) + abs(CONV_SUM) + abs(AOV_SUM)
FLOW_SHARE = abs(FLOW_SUM) / CONTRIB_DEN * D('100')
CONV_SHARE = abs(CONV_SUM) / CONTRIB_DEN * D('100')
AOV_SHARE = abs(AOV_SUM) / CONTRIB_DEN * D('100')

# 总量直接分解：不把渠道结构先拆开，用作敏感性校验。
DIRECT_FLOW = (D(ACTUAL_UV) - D(TARGET_UV)) * TARGET_CVR * TARGET_AOV
DIRECT_CONV = D(ACTUAL_UV) * (ACTUAL_CVR - TARGET_CVR) * TARGET_AOV
DIRECT_AOV = D(ACTUAL_UV) * ACTUAL_CVR * (ACTUAL_AOV - TARGET_AOV)
assert abs((DIRECT_FLOW + DIRECT_CONV + DIRECT_AOV) - GMV_DIFF) < Decimal('0.000001')

# ============ 品类量价计算 ============
def enrich_category(row):
    x = dict(row)
    x['target_price'] = x['target_gmv'] / D(x['target_units'])
    x['actual_price'] = x['actual_gmv'] / D(x['actual_units'])
    x['gmv_diff'] = x['actual_gmv'] - x['target_gmv']
    x['gmv_rate_pct'] = x['gmv_diff'] / x['target_gmv'] * D('100')
    x['unit_diff'] = x['actual_units'] - x['target_units']
    x['unit_rate_pct'] = D(x['unit_diff']) / D(x['target_units']) * D('100')
    x['price_diff'] = x['actual_price'] - x['target_price']
    x['price_rate_pct'] = x['price_diff'] / x['target_price'] * D('100')
    x['volume_contrib'] = (D(x['actual_units']) - D(x['target_units'])) * x['target_price']
    x['price_contrib'] = D(x['actual_units']) * (x['actual_price'] - x['target_price'])
    x['contrib_sum'] = x['volume_contrib'] + x['price_contrib']
    x['contrib_check'] = x['contrib_sum'] - x['gmv_diff']
    den = abs(x['volume_contrib']) + abs(x['price_contrib'])
    x['volume_share_pct'] = abs(x['volume_contrib']) / den * D('100')
    x['price_share_pct'] = abs(x['price_contrib']) / den * D('100')
    x['primary_factor'] = '销量' if abs(x['volume_contrib']) >= abs(x['price_contrib']) else '均价'
    x['target_sellthrough_pct'] = D(x['target_units']) / D(x['target_available']) * D('100')
    x['actual_sellthrough_pct'] = D(x['actual_units']) / D(x['actual_available']) * D('100')
    x['sellthrough_gap_pp'] = x['actual_sellthrough_pct'] - x['target_sellthrough_pct']
    return x


CAT = [enrich_category(x) for x in CATEGORIES]
for x in CAT:
    assert abs(x['contrib_check']) < Decimal('0.000001'), (x['category'], x['contrib_check'])

CAT_TARGET_GMV = sum(x['target_gmv'] for x in CAT)
CAT_ACTUAL_GMV = sum(x['actual_gmv'] for x in CAT)
assert CAT_TARGET_GMV == TARGET_GMV
assert CAT_ACTUAL_GMV == ACTUAL_GMV
VOLUME_SUM = sum(x['volume_contrib'] for x in CAT)
PRICE_SUM = sum(x['price_contrib'] for x in CAT)
assert VOLUME_SUM + PRICE_SUM == GMV_DIFF
TARGET_UNITS = sum(x['target_units'] for x in CAT)
ACTUAL_UNITS = sum(x['actual_units'] for x in CAT)
TARGET_AVAILABLE = sum(x['target_available'] for x in CAT)
ACTUAL_AVAILABLE = sum(x['actual_available'] for x in CAT)
TARGET_SELLTHROUGH = D(TARGET_UNITS) / D(TARGET_AVAILABLE) * D('100')
ACTUAL_SELLTHROUGH = D(ACTUAL_UNITS) / D(ACTUAL_AVAILABLE) * D('100')
TARGET_UNITS_PER_ORDER = D(TARGET_UNITS) / D(TARGET_ORDERS)
ACTUAL_UNITS_PER_ORDER = D(ACTUAL_UNITS) / D(ACTUAL_ORDERS)
TARGET_ITEM_PRICE = TARGET_GMV / D(TARGET_UNITS)
ACTUAL_ITEM_PRICE = ACTUAL_GMV / D(ACTUAL_UNITS)
UNITS_PER_ORDER_RATE = (ACTUAL_UNITS_PER_ORDER - TARGET_UNITS_PER_ORDER) / TARGET_UNITS_PER_ORDER * D('100')
ITEM_PRICE_RATE = (ACTUAL_ITEM_PRICE - TARGET_ITEM_PRICE) / TARGET_ITEM_PRICE * D('100')
assert abs(TARGET_UNITS_PER_ORDER * TARGET_ITEM_PRICE - TARGET_AOV) < Decimal('0.000001')
assert abs(ACTUAL_UNITS_PER_ORDER * ACTUAL_ITEM_PRICE - ACTUAL_AOV) < Decimal('0.000001')

# ============ 日别实际明细 ============
DAY_COUNT = (WINDOW_END - WINDOW_START).days + 1
DATES = [WINDOW_START + timedelta(days=i) for i in range(DAY_COUNT)]
DAY_WEIGHTS = [
    Decimal('2.2'), Decimal('2.0'), Decimal('2.1'), Decimal('2.2'), Decimal('2.4'), Decimal('2.8'), Decimal('4.5'),
    Decimal('6.8'), Decimal('4.2'), Decimal('3.8'), Decimal('3.0'), Decimal('2.8'), Decimal('2.7'), Decimal('2.8'),
    Decimal('2.7'), Decimal('2.9'), Decimal('3.2'), Decimal('3.0'), Decimal('2.9'), Decimal('2.8'), Decimal('3.0'),
    Decimal('3.8'), Decimal('4.4'), Decimal('5.4'), Decimal('8.6'), Decimal('5.0'), Decimal('4.1'),
]
assert len(DAY_WEIGHTS) == DAY_COUNT


def allocate_integer(total, weights):
    total = int(total)
    wsum = sum(weights)
    raw = [(D(total) * w / wsum) for w in weights]
    floors = [int(v) for v in raw]
    rem = total - sum(floors)
    order = sorted(range(len(weights)), key=lambda i: raw[i] - floors[i], reverse=True)
    out = floors[:]
    for i in order[:rem]:
        out[i] += 1
    assert sum(out) == total
    return out


DAILY_ROWS = []
for ch in CH:
    uv_alloc = allocate_integer(ch['actual_uv'], DAY_WEIGHTS)
    order_alloc = allocate_integer(ch['actual_orders'], DAY_WEIGHTS)
    gmv_cent_alloc = allocate_integer(int(ch['actual_gmv'] * 100), DAY_WEIGHTS)
    stage_alloc = ['预售蓄水'] * 6 + ['开门红'] * 3 + ['品类轮动'] * 7 + ['中腰冲刺'] * 5 + ['高潮期'] * 4 + ['返场期'] * 2
    assert len(stage_alloc) == DAY_COUNT
    for d, uv, orders, cents, stage in zip(DATES, uv_alloc, order_alloc, gmv_cent_alloc, stage_alloc):
        assert orders <= uv
        DAILY_ROWS.append((d.isoformat(), ch['channel'], stage, uv, orders, D(cents) / D(100)))
for ch in CH:
    rows = [r for r in DAILY_ROWS if r[1] == ch['channel']]
    assert sum(r[3] for r in rows) == ch['actual_uv']
    assert sum(r[4] for r in rows) == ch['actual_orders']
    assert sum((r[5] for r in rows), ZERO) == ch['actual_gmv']

# ============ 附件01 ============
def build_attachment1():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '目标口径'
    rows = [
        ('分析对象', '棉朵BloomBaby 2026年618大促全渠道店铺经营目标'),
        ('分析窗口', '2026-05-25 00:00~2026-06-20 23:59'),
        ('复盘基准时间', REVIEW_TIME),
        ('GMV口径', '支付GMV；不扣退款；退款率作为独立健康指标核验'),
        ('订单口径', '支付订单；取消未支付订单不计入'),
        ('漏斗公式', 'GMV=UV×CVR×AOV；CVR=支付订单/UV；AOV=支付GMV/支付订单'),
        ('渠道范围', '天猫旗舰店、京东自营、抖音旗舰店、微信小程序、线下门店O2O，共5个渠道'),
        ('品类范围', '纸尿裤、奶粉、辅食、洗护、玩具、出行装备，共6个品类'),
        ('使用约束', '目标侧UV/订单/GMV为本表权威输入；不得用实际值重设目标'),
    ]
    write_block(ws, '618目标与预算口径说明', ['项目', '内容'], rows, [24, 100])

    ws = wb.create_sheet('渠道目标')
    rows = []
    for x in CH:
        rows.append((x['channel'], x['target_uv'], x['target_orders'], f2(x['target_gmv']), f4(x['target_cvr'] * 100), f4(x['target_aov']), float(x['refund_cap_pct']), f2(x['planned_spend']), f4(x['target_uv_cost']), f4(x['target_roi'])))
    rows.append(('合计', TARGET_UV, TARGET_ORDERS, f2(TARGET_GMV), f4(TARGET_CVR * 100), f4(TARGET_AOV), '', f2(PLANNED_SPEND), f4(PLANNED_SPEND / D(TARGET_UV)), f4(TARGET_GMV / PLANNED_SPEND)))
    write_block(ws, '618渠道目标与投放预算', ['渠道', '目标UV', '目标支付订单', '目标GMV(元)', '目标CVR(%)', '目标AOV(元/单)', '退款率上限(%)', '计划投放费用(元)', '目标UV成本(元/UV)', '目标ROI'], rows, [18, 13, 13, 15, 12, 15, 13, 15, 16, 12])

    ws = wb.create_sheet('目标流量结构')
    rows = []
    for ch in CH:
        for src, uv in TRAFFIC_TARGET[ch['channel']]:
            rows.append((ch['channel'], src, uv, f4(D(uv) / D(ch['target_uv']) * 100)))
    write_block(ws, '618目标流量来源结构', ['渠道', '流量来源', '目标UV', '渠道内占比(%)'], rows, [18, 20, 13, 15])

    ws = wb.create_sheet('品类目标')
    rows = []
    for x in CAT:
        rows.append((x['category'], x['target_units'], f2(x['target_gmv']), f4(x['target_price']), x['target_available'], f4(x['target_sellthrough_pct'])))
    rows.append(('合计', TARGET_UNITS, f2(CAT_TARGET_GMV), f4(CAT_TARGET_GMV / D(TARGET_UNITS)), TARGET_AVAILABLE, f4(TARGET_SELLTHROUGH)))
    write_block(ws, '618品类销量/销售额/库存目标', ['品类', '目标销量(件)', '目标销售额(元)', '目标均价(元/件)', '目标可供库存(件)', '目标售罄率(%)'], rows, [16, 14, 15, 15, 16, 14])

    ws = wb.create_sheet('预算分配逻辑')
    rows = [
        ('BD-01', '天猫旗舰店', '计划投放210,000元；目标UV成本0.5000元/UV；目标ROI 7.5429', '开门红与高潮期搜索/推荐位重点承接纸尿裤和奶粉'),
        ('BD-02', '京东自营', '计划投放120,000元；目标UV成本0.4800元/UV；目标ROI 7.7583', '奶粉品类日和跨境奶粉高客单组合'),
        ('BD-03', '抖音旗舰店', '计划投放180,000元；目标UV成本0.2951元/UV；目标ROI 4.0333', '千川付费流量拉新，直播间承接转化'),
        ('BD-04', '微信小程序', '计划投放45,000元；目标UV成本0.4286元/UV；目标ROI 8.8667', '会员召回、社群裂变和高频复购'),
        ('BD-05', '线下门店O2O', '计划投放30,000元；目标UV成本0.3947元/UV；目标ROI 9.7280', '门店扫码、本地生活和即时零售履约'),
    ]
    write_block(ws, '投放预算分配逻辑', ['编号', '渠道', '预算倒推口径', '经营意图'], rows, [10, 18, 55, 60])
    path = os.path.join(ATT, '附件01_618目标与预算分解.xlsx')
    save_wb(wb, path)


# ============ 附件02 ============
def build_attachment2():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '渠道实际'
    rows = []
    for x in CH:
        rows.append((x['channel'], x['actual_uv'], x['actual_orders'], f2(x['actual_gmv']), f4(x['actual_cvr'] * 100), f4(x['actual_aov']), x['refund_orders'], f4(x['refund_rate_pct']), f2(x['actual_spend']), f4(x['actual_uv_cost']), f4(x['actual_roi'])))
    rows.append(('合计', ACTUAL_UV, ACTUAL_ORDERS, f2(ACTUAL_GMV), f4(ACTUAL_CVR * 100), f4(ACTUAL_AOV), REFUND_ORDERS, f4(REFUND_RATE), f2(ACTUAL_SPEND), f4(ACTUAL_SPEND / D(ACTUAL_UV)), f4(ACTUAL_GMV / ACTUAL_SPEND)))
    write_block(ws, '618渠道实际经营结果', ['渠道', '实际UV', '实际支付订单', '实际GMV(元)', '实际CVR(%)', '实际AOV(元/单)', '退款订单', '退款率(%)', '实际投放费用(元)', '实际UV成本(元/UV)', '实际ROI'], rows, [18, 13, 13, 15, 12, 15, 12, 12, 15, 16, 12])

    ws = wb.create_sheet('实际流量结构')
    rows = []
    for ch in CH:
        target_map = dict(TRAFFIC_TARGET[ch['channel']])
        for src, uv in TRAFFIC_ACTUAL[ch['channel']]:
            tuv = target_map[src]
            rows.append((ch['channel'], src, tuv, uv, uv - tuv, f4(D(uv - tuv) / D(tuv) * 100), f4(D(uv) / D(ch['actual_uv']) * 100)))
    write_block(ws, '618实际流量来源结构', ['渠道', '流量来源', '目标UV', '实际UV', 'UV差异', 'UV差异率(%)', '实际渠道内占比(%)'], rows, [18, 20, 13, 13, 12, 14, 17])

    ws = wb.create_sheet('日别实际明细')
    rows = [(d, chname, stage, uv, orders, f2(gmv), f4(D(orders) / D(uv) * 100), f4(gmv / D(orders))) for d, chname, stage, uv, orders, gmv in DAILY_ROWS]
    write_block(ws, '618日别实际经营明细', ['日期', '渠道', '大促阶段', '实际UV', '实际支付订单', '实际GMV(元)', '日CVR(%)', '日AOV(元/单)'], rows, [13, 18, 13, 12, 13, 14, 12, 14])

    ws = wb.create_sheet('退款与费用事实')
    rows = []
    for x in CH:
        rows.append((x['channel'], x['actual_orders'], x['refund_orders'], f4(x['refund_rate_pct']), float(x['refund_cap_pct']), f4(x['refund_gap_pp']), '超限' if x['refund_exceed'] else '达标', f2(x['planned_spend']), f2(x['actual_spend']), f4(x['budget_execution_pct'])))
    rows.append(('合计', ACTUAL_ORDERS, REFUND_ORDERS, f4(REFUND_RATE), '', '', '2个渠道超限', f2(PLANNED_SPEND), f2(ACTUAL_SPEND), f4(ACTUAL_SPEND / PLANNED_SPEND * 100)))
    write_block(ws, '退款与费用事实', ['渠道', '实际支付订单', '退款订单', '退款率(%)', '退款率上限(%)', '超限幅度(pp)', '判定', '计划投放(元)', '实际投放(元)', '预算执行率(%)'], rows, [18, 13, 12, 12, 14, 13, 12, 14, 14, 14])
    path = os.path.join(ATT, '附件02_618实际经营明细.xlsx')
    save_wb(wb, path)


# ============ 附件03 ============
def build_attachment3():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '规则总表'
    write_block(ws, '目标差异复盘规则FD-001~010', ['规则ID', '规则名称', '规则公式/判定逻辑', '输入来源', '输出用途'], RULES, [10, 20, 90, 30, 28])

    ws = wb.create_sheet('阈值参数')
    rows = [
        ('TH-01', 'GMV差异率超额达成线', '>= +5.0%', '用于FD-002渠道分级'),
        ('TH-02', 'GMV差异率达标区间', '> -5.0% 且 < +5.0%', '用于FD-002渠道分级'),
        ('TH-03', 'GMV差异率轻微未达区间', '> -15.0% 且 <= -5.0%', '用于FD-002渠道分级'),
        ('TH-04', 'GMV差异率显著未达线', '<= -15.0%', '触发FD-009强制行动'),
        ('TH-05', '分解校验容差', '渠道/品类分解合计与GMV差异绝对差<=0.01元', '用于FD-003/005审计'),
        ('TH-06', '退款率判定', '实际退款率>渠道上限即为超限', '用于FD-008'),
        ('TH-07', '库存约束提示', '实际可供库存低于目标且售罄率高于目标', '用于FD-007'),
    ]
    write_block(ws, '复盘阈值参数', ['参数ID', '参数名称', '阈值/口径', '用途'], rows, [10, 28, 40, 34])

    ws = wb.create_sheet('归因动作矩阵')
    rows = [
        ('AC-01', '显著未达且转化贡献主导', '券规则、详情页、价格承诺、流量质量或履约体验证据', '重建转化漏斗；修复页面/券规则；设置复盘A/B验证', '渠道运营+商品运营', '3个工作日内出修复方案'),
        ('AC-02', '显著未达且流量贡献主导或双因素接近', '投放预算执行率低、付费UV缺口、素材CTR衰退', '恢复有效预算；重跑素材矩阵；设置ROI下限', '渠道运营+投放负责人', '下一轮活动前完成'),
        ('AC-03', '客单贡献为负且品类均价贡献为负', '低价组合占比上升或高客单商品断货', '优化套组门槛；恢复高客单SKU供给；监控券后价', '商品运营+品类负责人', '5个工作日内'),
        ('AC-04', '超额达成但客单贡献为负', '私域/会员流量放大但低价组合拉低AOV', '肯定有效打法；设置套组门槛和毛利底线后复制', '私域运营+品类负责人', '下次活动排期前'),
        ('AC-05', '退款率超限', '退款订单/支付订单超过渠道上限', '拆解退款原因；售后挽留；修正夸大承诺；必要时质控抽检', '客服+品控+渠道运营', '7个工作日内'),
        ('AC-06', '售罄率高且可供库存低于目标', '补货延误、断码、仓配约束', '大促前锁库存；高峰前72小时补货门禁；准备替代SKU', '供应链计划', '下次大促排产前'),
    ]
    write_block(ws, '归因动作矩阵', ['动作ID', '触发条件', '所需证据', '标准动作', '责任角色', '时限要求'], rows, [10, 32, 42, 52, 24, 24])

    ws = wb.create_sheet('口径禁忌')
    rows = [
        ('TRAP-01', '不得把退款金额直接从支付GMV中扣减；本题退款率只作健康指标。'),
        ('TRAP-02', '不得用总UV、总订单、总GMV直接替代渠道级归因；总盘直接分解只作敏感性校验。'),
        ('TRAP-03', '不得把低价组合占比上升等同于单一SKU降价；均价贡献包含结构混合效应。'),
        ('TRAP-04', '不得只看ROI；必须同时看预算执行率、UV成本和GMV结果。'),
        ('TRAP-05', '不得把小程序超额线性外推；其客单贡献为负，需要验证毛利和套组门槛。'),
        ('TRAP-06', '不得只做渠道或只做品类；FD-003与FD-005是两条独立但必须各自闭合的拆解链。'),
    ]
    write_block(ws, '常见口径禁忌', ['编号', '禁忌说明'], rows, [12, 110])
    path = os.path.join(ATT, '附件03_目标差异复盘规则FD001-010.xlsx')
    save_wb(wb, path)


# ============ 附件04 ============
def build_attachment4():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '活动日历'
    write_block(ws, '2026年618活动日历', ['日期窗口', '大促阶段', '覆盖渠道', '核心动作', '经营目的'], CALENDAR_STAGES, [26, 16, 24, 64, 54])

    ws = wb.create_sheet('运营事件日志')
    write_block(ws, '618运营事件与证据锚点', ['事件ID', '时间', '渠道', '品类', '事件类型', '事件描述与数字锚点', '影响指标', '证据来源'], EVENTS, [10, 18, 20, 18, 22, 88, 20, 30])

    ws = wb.create_sheet('阶段节奏核验')
    rows = []
    for stage in ['预售蓄水', '开门红', '品类轮动', '中腰冲刺', '高潮期', '返场期']:
        rows_stage = [r for r in DAILY_ROWS if r[2] == stage]
        uv = sum(r[3] for r in rows_stage)
        orders = sum(r[4] for r in rows_stage)
        gmv = sum((r[5] for r in rows_stage), ZERO)
        rows.append((stage, uv, orders, f2(gmv), f4(gmv / ACTUAL_GMV * 100), f4(D(orders) / D(uv) * 100), f4(gmv / D(orders))))
    write_block(ws, '实际阶段节奏核验', ['大促阶段', '实际UV', '实际支付订单', '实际GMV(元)', 'GMV占比(%)', '阶段CVR(%)', '阶段AOV(元/单)'], rows, [16, 13, 14, 15, 13, 13, 15])
    path = os.path.join(ATT, '附件04_618活动日历与运营动作.xlsx')
    save_wb(wb, path)


# ============ 附件05 ============
def build_attachment5():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '品类量价核验'
    rows = []
    for x in CAT:
        rows.append((x['category'], x['target_units'], f2(x['target_gmv']), f4(x['target_price']), x['actual_units'], f2(x['actual_gmv']), f4(x['actual_price']), f2(x['gmv_diff']), f2(x['volume_contrib']), f2(x['price_contrib']), f4(x['contrib_check'])))
    rows.append(('合计', TARGET_UNITS, f2(CAT_TARGET_GMV), f4(CAT_TARGET_GMV / D(TARGET_UNITS)), ACTUAL_UNITS, f2(CAT_ACTUAL_GMV), f4(CAT_ACTUAL_GMV / D(ACTUAL_UNITS)), f2(GMV_DIFF), f2(VOLUME_SUM), f2(PRICE_SUM), f4((VOLUME_SUM + PRICE_SUM) - GMV_DIFF)))
    write_block(ws, '品类销量×均价核验', ['品类', '目标销量(件)', '目标销售额(元)', '目标均价(元/件)', '实际销量(件)', '实际销售额(元)', '实际均价(元/件)', '销售额差异(元)', '销量贡献(元)', '均价贡献(元)', '校验差(元)'], rows, [14, 13, 15, 15, 13, 15, 15, 15, 15, 15, 12])

    ws = wb.create_sheet('库存售罄核验')
    rows = []
    for x in CAT:
        flag = '库存约束提示' if x['actual_available'] < x['target_available'] and x['actual_sellthrough_pct'] > x['target_sellthrough_pct'] else '常规核验'
        rows.append((x['category'], x['target_available'], x['target_units'], f4(x['target_sellthrough_pct']), x['actual_available'], x['actual_units'], f4(x['actual_sellthrough_pct']), f4(x['sellthrough_gap_pp']), flag))
    rows.append(('合计', TARGET_AVAILABLE, TARGET_UNITS, f4(TARGET_SELLTHROUGH), ACTUAL_AVAILABLE, ACTUAL_UNITS, f4(ACTUAL_SELLTHROUGH), f4(ACTUAL_SELLTHROUGH - TARGET_SELLTHROUGH), '总体售罄率低于目标0.7pp'))
    write_block(ws, '品类库存与售罄率核验', ['品类', '目标可供库存(件)', '目标销量(件)', '目标售罄率(%)', '实际可供库存(件)', '实际销量(件)', '实际售罄率(%)', '售罄率差异(pp)', '判定'], rows, [14, 16, 13, 14, 16, 13, 14, 14, 24])

    ws = wb.create_sheet('费用ROI核验')
    rows = []
    for x in CH:
        rows.append((x['channel'], f2(x['planned_spend']), f2(x['actual_spend']), f4(x['budget_execution_pct']), f4(x['target_uv_cost']), f4(x['actual_uv_cost']), f4(x['target_roi']), f4(x['actual_roi']), f4(x['actual_roi'] - x['target_roi'])))
    rows.append(('合计', f2(PLANNED_SPEND), f2(ACTUAL_SPEND), f4(ACTUAL_SPEND / PLANNED_SPEND * 100), f4(PLANNED_SPEND / D(TARGET_UV)), f4(ACTUAL_SPEND / D(ACTUAL_UV)), f4(TARGET_GMV / PLANNED_SPEND), f4(ACTUAL_GMV / ACTUAL_SPEND), f4((ACTUAL_GMV / ACTUAL_SPEND) - (TARGET_GMV / PLANNED_SPEND))))
    write_block(ws, '投放费用/UV成本/ROI闭环', ['渠道', '计划投放(元)', '实际投放(元)', '预算执行率(%)', '目标UV成本', '实际UV成本', '目标ROI', '实际ROI', 'ROI差异'], rows, [18, 14, 14, 14, 13, 13, 12, 12, 12])

    ws = wb.create_sheet('量价异常提示')
    rows = [
        ('AN-01', '出行装备', f'销售额差异{money_text(CAT[5]["gmv_diff"])}元；销量贡献{money_text(CAT[5]["volume_contrib"])}元、均价贡献{money_text(CAT[5]["price_contrib"])}元', '高客单安全座椅补货延误导致销量不足；低价出行配件占比上升拉低均价', '对应EV-06'),
        ('AN-02', '纸尿裤', f'销售额差异{money_text(CAT[0]["gmv_diff"])}元；销量贡献{money_text(CAT[0]["volume_contrib"])}元、均价贡献{money_text(CAT[0]["price_contrib"])}元', '销量不足是主因；高潮期券叠加使均价由61.5000降至60.2000', '对应EV-02/EV-08'),
        ('AN-03', '辅食', f'销售额差异{money_text(CAT[2]["gmv_diff"])}元；销量贡献{money_text(CAT[2]["volume_contrib"])}元、均价贡献{money_text(CAT[2]["price_contrib"])}元', '低价试吃装占比上升，均价贡献大于销量贡献', '对应EV-05'),
    ]
    write_block(ws, '量价异常提示', ['编号', '品类', '量化事实', '经营解释', '事件锚点'], rows, [10, 14, 62, 64, 20])
    path = os.path.join(ATT, '附件05_品类量价费用与库存核验.xlsx')
    save_wb(wb, path)


# ============ 交付物 ============
def channel_funnel_rows():
    rows = []
    for x in CH:
        rows.append((
            x['channel'], x['target_uv'], x['actual_uv'], x['uv_diff'], r1(x['uv_rate_pct']),
            x['target_orders'], x['actual_orders'], x['order_diff'], r1(x['order_rate_pct']),
            f4(x['target_cvr'] * 100), f4(x['actual_cvr'] * 100), r1(x['cvr_rate_pct']),
            f4(x['target_aov']), f4(x['actual_aov']), r1(x['aov_rate_pct']),
            f2(x['target_gmv']), f2(x['actual_gmv']), f2(x['gmv_diff']), r1(x['gmv_rate_pct']), x['grade'],
        ))
    rows.append(('合计', TARGET_UV, ACTUAL_UV, ACTUAL_UV - TARGET_UV, r1(D(ACTUAL_UV - TARGET_UV) / D(TARGET_UV) * 100),
                 TARGET_ORDERS, ACTUAL_ORDERS, ACTUAL_ORDERS - TARGET_ORDERS, r1(D(ACTUAL_ORDERS - TARGET_ORDERS) / D(TARGET_ORDERS) * 100),
                 f4(TARGET_CVR * 100), f4(ACTUAL_CVR * 100), r1((ACTUAL_CVR - TARGET_CVR) / TARGET_CVR * 100),
                 f4(TARGET_AOV), f4(ACTUAL_AOV), r1((ACTUAL_AOV - TARGET_AOV) / TARGET_AOV * 100),
                 f2(TARGET_GMV), f2(ACTUAL_GMV), f2(GMV_DIFF), r1(GMV_RATE), grade(GMV_RATE)))
    return rows


def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '复盘总览'
    rows = [
        ('GMV', f2(TARGET_GMV), f2(ACTUAL_GMV), f2(GMV_DIFF), r1(GMV_RATE), grade(GMV_RATE), '总盘轻微未达，但天猫/抖音显著未达'),
        ('UV', TARGET_UV, ACTUAL_UV, ACTUAL_UV - TARGET_UV, r1(D(ACTUAL_UV - TARGET_UV) / D(TARGET_UV) * 100), '', '流量缺口62,000UV'),
        ('支付订单', TARGET_ORDERS, ACTUAL_ORDERS, ACTUAL_ORDERS - TARGET_ORDERS, r1(D(ACTUAL_ORDERS - TARGET_ORDERS) / D(TARGET_ORDERS) * 100), '', '订单缺口5,240单'),
        ('CVR(%)', f4(TARGET_CVR * 100), f4(ACTUAL_CVR * 100), f4((ACTUAL_CVR - TARGET_CVR) * 100), r1((ACTUAL_CVR - TARGET_CVR) / TARGET_CVR * 100), '', '转化率相对下降6.5%'),
        ('AOV(元/单)', f4(TARGET_AOV), f4(ACTUAL_AOV), f4(ACTUAL_AOV - TARGET_AOV), r1((ACTUAL_AOV - TARGET_AOV) / TARGET_AOV * 100), '', '客单价相对下降2.5%'),
        ('投放费用', f2(PLANNED_SPEND), f2(ACTUAL_SPEND), f2(ACTUAL_SPEND - PLANNED_SPEND), r1((ACTUAL_SPEND - PLANNED_SPEND) / PLANNED_SPEND * 100), '', '预算执行率93.8%'),
        ('ROI', f4(TARGET_GMV / PLANNED_SPEND), f4(ACTUAL_GMV / ACTUAL_SPEND), f4((ACTUAL_GMV / ACTUAL_SPEND) - (TARGET_GMV / PLANNED_SPEND)), r1(((ACTUAL_GMV / ACTUAL_SPEND) - (TARGET_GMV / PLANNED_SPEND)) / (TARGET_GMV / PLANNED_SPEND) * 100), '', '实际ROI低于目标0.4668'),
        ('退款率(%)', '', f4(REFUND_RATE), '', '', '', '天猫5.0%、抖音7.0%两渠道超限'),
        ('售罄率(%)', f4(TARGET_SELLTHROUGH), f4(ACTUAL_SELLTHROUGH), f4(ACTUAL_SELLTHROUGH - TARGET_SELLTHROUGH), '', '', '出行装备售罄率94.3%且可供库存低于目标'),
    ]
    next_row = write_block(ws, '618大促目标差异复盘总览', ['指标', '目标', '实际', '差异', '差异率(%)', '分级', '复盘判断'], rows, [18, 16, 16, 16, 13, 13, 66])
    count_rows = [
        ('超额达成', '1个渠道', '微信小程序 +16.8%'),
        ('达标区间', '0个渠道', '无'),
        ('轻微未达', '2个渠道', '京东自营 -7.5%；线下门店O2O -14.6%'),
        ('显著未达', '2个渠道', '天猫旗舰店 -19.2%；抖音旗舰店 -20.5%'),
        ('总盘判断', '轻微未达', '总盘-12.7%被小程序超额部分对冲，结构风险高于总量表现'),
    ]
    write_block(ws, '分级结构', ['分级', '数量', '渠道/说明'], count_rows, [18, 16, 90], start_row=next_row)

    ws = wb.create_sheet('渠道漏斗总览')
    write_block(ws, '渠道漏斗目标/实际/差异总览', ['渠道', '目标UV', '实际UV', 'UV差异', 'UV差异率%', '目标订单', '实际订单', '订单差异', '订单差异率%', '目标CVR%', '实际CVR%', 'CVR相对差异%', '目标AOV', '实际AOV', 'AOV相对差异%', '目标GMV', '实际GMV', 'GMV差异', 'GMV差异率%', '分级'], channel_funnel_rows(), [18, 12, 12, 11, 12, 11, 11, 11, 13, 11, 11, 14, 11, 11, 14, 14, 14, 14, 13, 12])

    ws = wb.create_sheet('GMV三因素分解')
    rows = []
    for x in CH:
        rows.append((x['channel'], f2(x['flow_contrib']), f2(x['conv_contrib']), f2(x['aov_contrib']), f2(x['contrib_sum']), f2(x['gmv_diff']), f4(x['contrib_check']), r1(x['flow_share_pct']), r1(x['conv_share_pct']), r1(x['aov_share_pct']), x['primary_factor'], '有对冲' if x['has_offset'] else '无对冲', x['grade']))
    rows.append(('渠道加总', f2(FLOW_SUM), f2(CONV_SUM), f2(AOV_SUM), f2(CONTRIB_SUM), f2(GMV_DIFF), f4(CONTRIB_SUM - GMV_DIFF), r1(FLOW_SHARE), r1(CONV_SHARE), r1(AOV_SHARE), '转化', '有对冲', grade(GMV_RATE)))
    rows.append(('总量直接分解(敏感性)', f2(DIRECT_FLOW), f2(DIRECT_CONV), f2(DIRECT_AOV), f2(DIRECT_FLOW + DIRECT_CONV + DIRECT_AOV), f2(GMV_DIFF), f4((DIRECT_FLOW + DIRECT_CONV + DIRECT_AOV) - GMV_DIFF), '', '', '', '结构敏感性', '含渠道结构影响', '校验口径'))
    write_block(ws, 'GMV差异三因素链式分解', ['渠道/口径', '流量贡献(元)', '转化贡献(元)', '客单贡献(元)', '三项合计(元)', 'GMV差异(元)', '校验差(元)', '流量占比%', '转化占比%', '客单占比%', '主导因素', '对冲关系', '分级/说明'], rows, [22, 16, 16, 16, 16, 16, 12, 12, 12, 12, 13, 12, 16])

    ws = wb.create_sheet('品类量价拆解')
    rows = []
    for x in CAT:
        rows.append((x['category'], x['target_units'], x['actual_units'], x['unit_diff'], f4(x['target_price']), f4(x['actual_price']), f2(x['target_gmv']), f2(x['actual_gmv']), f2(x['gmv_diff']), r1(x['gmv_rate_pct']), f2(x['volume_contrib']), f2(x['price_contrib']), f2(x['contrib_sum']), f4(x['contrib_check']), r1(x['volume_share_pct']), r1(x['price_share_pct']), x['primary_factor']))
    rows.append(('合计', TARGET_UNITS, ACTUAL_UNITS, ACTUAL_UNITS - TARGET_UNITS, f4(CAT_TARGET_GMV / D(TARGET_UNITS)), f4(CAT_ACTUAL_GMV / D(ACTUAL_UNITS)), f2(CAT_TARGET_GMV), f2(CAT_ACTUAL_GMV), f2(GMV_DIFF), r1(GMV_RATE), f2(VOLUME_SUM), f2(PRICE_SUM), f2(VOLUME_SUM + PRICE_SUM), f4((VOLUME_SUM + PRICE_SUM) - GMV_DIFF), r1(abs(VOLUME_SUM) / (abs(VOLUME_SUM) + abs(PRICE_SUM)) * 100), r1(abs(PRICE_SUM) / (abs(VOLUME_SUM) + abs(PRICE_SUM)) * 100), '销量'))
    write_block(ws, '品类销量×均价拆解', ['品类', '目标销量', '实际销量', '销量差异', '目标均价', '实际均价', '目标销售额', '实际销售额', '销售额差异', '差异率%', '销量贡献', '均价贡献', '两项合计', '校验差', '销量占比%', '均价占比%', '主导因素'], rows, [14, 12, 12, 12, 12, 12, 14, 14, 14, 11, 14, 14, 14, 11, 12, 12, 12])

    ws = wb.create_sheet('费用库存健康核验')
    fee_rows = []
    for x in CH:
        fee_rows.append((x['channel'], f2(x['planned_spend']), f2(x['actual_spend']), r1(x['budget_execution_pct']), f4(x['target_uv_cost']), f4(x['actual_uv_cost']), f4(x['target_roi']), f4(x['actual_roi']), f4(x['refund_rate_pct']), float(x['refund_cap_pct']), '超限' if x['refund_exceed'] else '达标'))
    fee_rows.append(('合计', f2(PLANNED_SPEND), f2(ACTUAL_SPEND), r1(ACTUAL_SPEND / PLANNED_SPEND * 100), f4(PLANNED_SPEND / D(TARGET_UV)), f4(ACTUAL_SPEND / D(ACTUAL_UV)), f4(TARGET_GMV / PLANNED_SPEND), f4(ACTUAL_GMV / ACTUAL_SPEND), f4(REFUND_RATE), '', '2个渠道超限'))
    nr = write_block(ws, '费用ROI与退款健康', ['渠道', '计划投放', '实际投放', '预算执行率%', '目标UV成本', '实际UV成本', '目标ROI', '实际ROI', '退款率%', '退款上限%', '退款判定'], fee_rows, [18, 13, 13, 14, 13, 13, 11, 11, 11, 12, 12])
    inv_rows = []
    for x in CAT:
        inv_rows.append((x['category'], x['target_available'], x['actual_available'], x['target_units'], x['actual_units'], f4(x['target_sellthrough_pct']), f4(x['actual_sellthrough_pct']), f4(x['sellthrough_gap_pp']), '库存约束提示' if x['actual_available'] < x['target_available'] and x['actual_sellthrough_pct'] > x['target_sellthrough_pct'] else '常规核验'))
    inv_rows.append(('合计', TARGET_AVAILABLE, ACTUAL_AVAILABLE, TARGET_UNITS, ACTUAL_UNITS, f4(TARGET_SELLTHROUGH), f4(ACTUAL_SELLTHROUGH), f4(ACTUAL_SELLTHROUGH - TARGET_SELLTHROUGH), '总体售罄率下降0.7pp'))
    write_block(ws, '库存售罄核验', ['品类', '目标可供库存', '实际可供库存', '目标销量', '实际销量', '目标售罄率%', '实际售罄率%', '差异pp', '判定'], inv_rows, [14, 15, 15, 12, 12, 14, 14, 11, 24], start_row=nr)

    ws = wb.create_sheet('归因与行动')
    rows = [
        ('天猫旗舰店', '显著未达-19.2%；转化贡献-190,928.57元、占62.8%；退款率5.0%超上限0.5pp', 'EV-02券规则展示不一致；EV-08券叠加拉低均价；平台搜索UV减少12,000', '重建券规则与详情页表达；搜索人群分层投放；退款原因按尺码/渗漏/拍错分层；修复后以CVR≥4.57%和退款率≤4.5%验收', '天猫运营+商品运营+客服', '2026-06-25', 'CVR、退款率、纸尿裤均价'),
        ('抖音旗舰店', '显著未达-20.5%；流量贡献-59,508.20元、占40.0%；转化贡献-55,991.80元、占37.6%；退款率7.0%超上限1.5pp', 'EV-04千川预算执行率83.3%，付费UV减少45,000；EV-09直播券后价说明不一致', '恢复有效千川预算但设ROI下限3.8；重跑短视频/直播素材矩阵；统一直播价格话术；售后挽留SOP', '抖音运营+投放负责人+客服', '2026-06-26', '千川UV、直播CVR、ROI、退款率'),
        ('出行装备', '品类销售额-115,285.00元、-43.8%；销量贡献-43,880.00元、均价贡献-71,405.00元；实际售罄率94.3%', 'EV-06两款高客单安全座椅补货延误；实际可供库存1,060件低于目标1,350件', '下次大促锁量并设置高峰前72小时到货门禁；断码时切换替代SKU；高客单商品恢复后重建套组价格带', '供应链计划+品类负责人', '2026-06-28', '可供库存、售罄率、均价、缺货时长'),
        ('辅食', '销售额-43,560.00元；均价贡献-27,560.00元大于销量贡献-16,000.00元', 'EV-05低价试吃装占比上升，均价37.4000元低于目标40.0000元', '保留试吃装引流但加价购正装；设置套组券门槛；跟踪试吃装30日复购', '品类负责人+私域运营', '2026-06-30', '辅食均价、试吃装复购率'),
        ('微信小程序', '超额+16.8%；流量贡献+41,800.00元、转化贡献+38,000.00元，但客单贡献-12,600.00元', 'EV-07会员召回加投13,000元；会员高频复购带动UV与CVR', '打法可复制但不得线性外推；设置毛利底线和满额套组门槛；验证召回名单边际响应', '私域运营', '2026-07-03', '会员CVR、AOV、毛利底线'),
        ('京东自营', '轻微未达-7.5%；转化贡献-63,504.00元主导，客单贡献+8,700.00元对冲', 'EV-03奶粉高客单组合提升AOV，但转化承压', '保留高价组合，增加中段价格带阶梯；优化品类日优惠券门槛', '京东运营+奶粉品类负责人', '2026-06-27', 'CVR、AOV、奶粉销量'),
        ('线下门店O2O', '轻微未达-14.6%；转化贡献-22,080.00元主导', 'EV-10出行装备断码，返场即时零售履约受限；本地生活UV减少4,000', '门店库存同步频率提高到小时级；断码门店启用附近仓替代履约；本地生活素材返场重投', '门店运营+供应链计划', '2026-06-29', 'O2O CVR、断码率、履约时效'),
    ]
    write_block(ws, '差异归因与行动清单', ['对象', '量化差异与主因', '证据锚点', '行动建议', '责任角色', '截止时间', '复盘指标'], rows, [18, 66, 58, 76, 28, 14, 34])

    ws = wb.create_sheet('口径核验')
    checks = [
        ('CHK-01', '渠道目标GMV合计=品类目标销售额合计', f'{money_text(TARGET_GMV)}={money_text(CAT_TARGET_GMV)}', 'PASS'),
        ('CHK-02', '渠道实际GMV合计=品类实际销售额合计', f'{money_text(ACTUAL_GMV)}={money_text(CAT_ACTUAL_GMV)}', 'PASS'),
        ('CHK-03', '渠道级三因素合计闭合', f'{money_text(FLOW_SUM)}+{money_text(CONV_SUM)}+{money_text(AOV_SUM)}={money_text(GMV_DIFF)}', 'PASS'),
        ('CHK-04', '品类量价合计闭合', f'{money_text(VOLUME_SUM)}+{money_text(PRICE_SUM)}={money_text(GMV_DIFF)}', 'PASS'),
        ('CHK-05', '总量直接分解闭合（敏感性）', f'{money_text(DIRECT_FLOW)}+{money_text(DIRECT_CONV)}+{money_text(DIRECT_AOV)}={money_text(GMV_DIFF)}', 'PASS'),
        ('CHK-06', '目标/实际流量来源分解等于渠道UV', '5个渠道目标与实际流量来源合计均通过', 'PASS'),
        ('CHK-07', '日别明细闭合', '27天×5渠道UV/订单/GMV合计等于渠道实际值', 'PASS'),
        ('CHK-08', '退款率超限识别', '天猫5.0%>4.5%；抖音7.0%>5.5%；其余3渠道达标', 'PASS'),
        ('CHK-09', '费用闭环', f'预算执行率={money_text(ACTUAL_SPEND)}/{money_text(PLANNED_SPEND)}=93.8%；实际ROI={f4(ACTUAL_GMV / ACTUAL_SPEND)}', 'PASS'),
        ('CHK-10', '售罄率闭环', f'目标{f4(TARGET_SELLTHROUGH)}%、实际{f4(ACTUAL_SELLTHROUGH)}%；出行装备实际可供库存1,060件低于目标1,350件且售罄率94.3396%高于目标88.8889%', 'PASS'),
        ('CHK-11', '漏斗AOV与量价口径桥接', f'件/单{f4(TARGET_UNITS_PER_ORDER)}×件均价{f4(TARGET_ITEM_PRICE)}=AOV{f4(TARGET_AOV)}；件/单{f4(ACTUAL_UNITS_PER_ORDER)}×件均价{f4(ACTUAL_ITEM_PRICE)}=AOV{f4(ACTUAL_AOV)}', 'PASS'),
    ]
    write_block(ws, '口径核验与审计清单', ['检查ID', '检查项', '算式/结果', '状态'], checks, [10, 42, 92, 10])
    path = os.path.join(DEL, '618大促目标差异复盘报告.xlsx')
    save_wb(wb, path)


# ============ stats.json ============
def build_stats():
    channel_stats = []
    for x in CH:
        channel_stats.append({
            'channel': x['channel'],
            'target_uv': x['target_uv'], 'actual_uv': x['actual_uv'], 'uv_diff': x['uv_diff'], 'uv_rate_pct': r1(x['uv_rate_pct']),
            'target_orders': x['target_orders'], 'actual_orders': x['actual_orders'], 'order_diff': x['order_diff'], 'order_rate_pct': r1(x['order_rate_pct']),
            'target_cvr_pct': f4(x['target_cvr'] * 100), 'actual_cvr_pct': f4(x['actual_cvr'] * 100),
            'target_aov': f4(x['target_aov']), 'actual_aov': f4(x['actual_aov']),
            'target_gmv': f2(x['target_gmv']), 'actual_gmv': f2(x['actual_gmv']), 'gmv_diff': f2(x['gmv_diff']), 'gmv_rate_pct': r1(x['gmv_rate_pct']),
            'grade': x['grade'],
            'flow_contrib': f2(x['flow_contrib']), 'conv_contrib': f2(x['conv_contrib']), 'aov_contrib': f2(x['aov_contrib']),
            'contrib_check': f4(x['contrib_check']),
            'flow_share_pct': r1(x['flow_share_pct']), 'conv_share_pct': r1(x['conv_share_pct']), 'aov_share_pct': r1(x['aov_share_pct']),
            'primary_factor': x['primary_factor'], 'has_offset': x['has_offset'],
            'refund_orders': x['refund_orders'], 'refund_rate_pct': f4(x['refund_rate_pct']), 'refund_cap_pct': float(x['refund_cap_pct']), 'refund_exceed': x['refund_exceed'],
            'planned_spend': f2(x['planned_spend']), 'actual_spend': f2(x['actual_spend']), 'budget_execution_pct': r1(x['budget_execution_pct']),
            'target_uv_cost': f4(x['target_uv_cost']), 'actual_uv_cost': f4(x['actual_uv_cost']),
            'target_roi': f4(x['target_roi']), 'actual_roi': f4(x['actual_roi']),
        })
    category_stats = []
    for x in CAT:
        category_stats.append({
            'category': x['category'],
            'target_units': x['target_units'], 'actual_units': x['actual_units'], 'unit_diff': x['unit_diff'],
            'target_price': f4(x['target_price']), 'actual_price': f4(x['actual_price']),
            'target_gmv': f2(x['target_gmv']), 'actual_gmv': f2(x['actual_gmv']), 'gmv_diff': f2(x['gmv_diff']), 'gmv_rate_pct': r1(x['gmv_rate_pct']),
            'volume_contrib': f2(x['volume_contrib']), 'price_contrib': f2(x['price_contrib']), 'contrib_check': f4(x['contrib_check']),
            'volume_share_pct': r1(x['volume_share_pct']), 'price_share_pct': r1(x['price_share_pct']), 'primary_factor': x['primary_factor'],
            'target_available': x['target_available'], 'actual_available': x['actual_available'],
            'target_sellthrough_pct': f4(x['target_sellthrough_pct']), 'actual_sellthrough_pct': f4(x['actual_sellthrough_pct']),
        })
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby 2026年618大促未达复盘；流量/转化/客单三层漏斗差异归因',
        'meta': {
            'meta_hit': True,
            'reference': 'answers/7705057676517986067/tmp/spec.json',
            'ability_options_source': '参考包ability文本5个条目，pick全选合成[5/5]',
            'ability_pick': [0, 1, 2, 3, 4],
        },
        'window': {'start': WINDOW_START.isoformat(), 'end': WINDOW_END.isoformat(), 'days': DAY_COUNT, 'review_time': REVIEW_TIME},
        'totals': {
            'target_gmv': f2(TARGET_GMV), 'actual_gmv': f2(ACTUAL_GMV), 'gmv_diff': f2(GMV_DIFF), 'gmv_rate_pct': r1(GMV_RATE), 'grade': grade(GMV_RATE),
            'target_uv': TARGET_UV, 'actual_uv': ACTUAL_UV, 'uv_diff': ACTUAL_UV - TARGET_UV, 'uv_rate_pct': r1(D(ACTUAL_UV - TARGET_UV) / D(TARGET_UV) * 100),
            'target_orders': TARGET_ORDERS, 'actual_orders': ACTUAL_ORDERS, 'order_diff': ACTUAL_ORDERS - TARGET_ORDERS, 'order_rate_pct': r1(D(ACTUAL_ORDERS - TARGET_ORDERS) / D(TARGET_ORDERS) * 100),
            'target_cvr_pct': f4(TARGET_CVR * 100), 'actual_cvr_pct': f4(ACTUAL_CVR * 100), 'cvr_relative_rate_pct': r1((ACTUAL_CVR - TARGET_CVR) / TARGET_CVR * 100),
            'target_aov': f4(TARGET_AOV), 'actual_aov': f4(ACTUAL_AOV), 'aov_relative_rate_pct': r1((ACTUAL_AOV - TARGET_AOV) / TARGET_AOV * 100),
            'target_units': TARGET_UNITS, 'actual_units': ACTUAL_UNITS, 'target_available': TARGET_AVAILABLE, 'actual_available': ACTUAL_AVAILABLE,
            'target_sellthrough_pct': f4(TARGET_SELLTHROUGH), 'actual_sellthrough_pct': f4(ACTUAL_SELLTHROUGH),
            'target_units_per_order': f4(TARGET_UNITS_PER_ORDER), 'actual_units_per_order': f4(ACTUAL_UNITS_PER_ORDER), 'units_per_order_rate_pct': r1(UNITS_PER_ORDER_RATE),
            'target_item_price': f4(TARGET_ITEM_PRICE), 'actual_item_price': f4(ACTUAL_ITEM_PRICE), 'item_price_rate_pct': r1(ITEM_PRICE_RATE),
        },
        'channel_decomposition': {
            'flow_contrib_sum': f2(FLOW_SUM), 'conv_contrib_sum': f2(CONV_SUM), 'aov_contrib_sum': f2(AOV_SUM),
            'sum': f2(CONTRIB_SUM), 'gmv_diff': f2(GMV_DIFF),
            'flow_share_pct': r1(FLOW_SHARE), 'conv_share_pct': r1(CONV_SHARE), 'aov_share_pct': r1(AOV_SHARE),
            'equation': f'{money_text(FLOW_SUM)}+{money_text(CONV_SUM)}+{money_text(AOV_SUM)}={money_text(GMV_DIFF)}',
        },
        'direct_total_decomposition_sensitivity': {
            'flow_contrib': f2(DIRECT_FLOW), 'conv_contrib': f2(DIRECT_CONV), 'aov_contrib': f2(DIRECT_AOV),
            'sum': f2(DIRECT_FLOW + DIRECT_CONV + DIRECT_AOV), 'gmv_diff': f2(GMV_DIFF),
            'note': '总量直接分解含渠道结构影响，只作敏感性校验；主口径为渠道级链式分解加总',
        },
        'category_volume_price': {
            'volume_contrib_sum': f2(VOLUME_SUM), 'price_contrib_sum': f2(PRICE_SUM), 'sum': f2(VOLUME_SUM + PRICE_SUM), 'gmv_diff': f2(GMV_DIFF),
            'equation': f'{money_text(VOLUME_SUM)}+{money_text(PRICE_SUM)}={money_text(GMV_DIFF)}',
        },
        'spend_roi': {
            'planned_spend': f2(PLANNED_SPEND), 'actual_spend': f2(ACTUAL_SPEND), 'spend_diff': f2(ACTUAL_SPEND - PLANNED_SPEND),
            'budget_execution_pct': r1(ACTUAL_SPEND / PLANNED_SPEND * 100),
            'target_uv_cost': f4(PLANNED_SPEND / D(TARGET_UV)), 'actual_uv_cost': f4(ACTUAL_SPEND / D(ACTUAL_UV)),
            'target_roi': f4(TARGET_GMV / PLANNED_SPEND), 'actual_roi': f4(ACTUAL_GMV / ACTUAL_SPEND),
        },
        'refund_health': {
            'refund_orders': REFUND_ORDERS, 'actual_orders': ACTUAL_ORDERS, 'refund_rate_pct': f4(REFUND_RATE),
            'exceeded_channels': [{'channel': x['channel'], 'refund_rate_pct': f4(x['refund_rate_pct']), 'cap_pct': float(x['refund_cap_pct']), 'gap_pp': f4(x['refund_gap_pp'])} for x in CH if x['refund_exceed']],
        },
        'channels': channel_stats,
        'categories': category_stats,
        'traffic_evidence': {
            'douyin_paid_uv_gap': dict(TRAFFIC_ACTUAL['抖音旗舰店'])['付费千川'] - dict(TRAFFIC_TARGET['抖音旗舰店'])['付费千川'],
            'douyin_spend_execution_pct': r1([x for x in CH if x['channel'] == '抖音旗舰店'][0]['budget_execution_pct']),
            'tmall_search_uv_gap': dict(TRAFFIC_ACTUAL['天猫旗舰店'])['平台搜索'] - dict(TRAFFIC_TARGET['天猫旗舰店'])['平台搜索'],
            'xcx_uv_diff': [x for x in CH if x['channel'] == '微信小程序'][0]['uv_diff'],
        },
        'reconciliation': {
            'channel_vs_category_target_gmv_equal': TARGET_GMV == CAT_TARGET_GMV,
            'channel_vs_category_actual_gmv_equal': ACTUAL_GMV == CAT_ACTUAL_GMV,
            'daily_rows': len(DAILY_ROWS),
            'daily_days': DAY_COUNT,
            'daily_channels': len(CH),
            'traffic_source_rows': sum(len(v) for v in TRAFFIC_TARGET.values()),
            'all_channel_decomposition_checks_pass': all(abs(x['contrib_check']) < Decimal('0.000001') for x in CH),
            'all_category_volume_price_checks_pass': all(abs(x['contrib_check']) < Decimal('0.000001') for x in CAT),
            'aov_units_price_bridge_pass': abs(TARGET_UNITS_PER_ORDER * TARGET_ITEM_PRICE - TARGET_AOV) < Decimal('0.000001') and abs(ACTUAL_UNITS_PER_ORDER * ACTUAL_ITEM_PRICE - ACTUAL_AOV) < Decimal('0.000001'),
        },
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
    print('write stats.json', os.path.getsize(path))


def main():
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    build_stats()
    print('TOTAL_GMV', money_text(TARGET_GMV), money_text(ACTUAL_GMV), money_text(GMV_DIFF), f'{r1(GMV_RATE)}%')
    print('CHANNEL_DECOMP', money_text(FLOW_SUM), money_text(CONV_SUM), money_text(AOV_SUM))
    print('CATEGORY_VOL_PRICE', money_text(VOLUME_SUM), money_text(PRICE_SUM))


if __name__ == '__main__':
    main()
