#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037509497327396 复盘店铺目标差异（P1 meta_hit=true）
# 场景：棉朵BloomBaby 2025年度品类复盘；全年口径、品类×量价拆解、异常品类深挖。
import json
import os
import sys
from decimal import Decimal, ROUND_FLOOR, ROUND_HALF_UP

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

TID = '7709037509497327396'
D0 = Decimal('0')
D1 = Decimal('1')
CENT = Decimal('0.01')
MONTHS = list(range(1, 13))
MONTH_NAMES = ['1月', '2月', '3月', '4月', '5月', '6月', '7月', '8月', '9月', '10月', '11月', '12月']
PROMO_EVENTS = ['年货节', '春节低谷', '38节', '日常', '母亲节/520', '618大促', '暑期日常', '88会员节', '99节', '国庆预热', '双11大促', '双12/年货预热']
PROMO_WEIGHTS = [Decimal('1.00'), Decimal('1.00'), Decimal('1.05'), Decimal('1.00'), Decimal('1.00'), Decimal('1.15'), Decimal('1.00'), Decimal('1.00'), Decimal('1.03'), Decimal('1.00'), Decimal('1.20'), Decimal('1.08')]
SEASON_GROUPS = {
    '耗材基准型': [Decimal('7.2'), Decimal('6.2'), Decimal('8.3'), Decimal('7.7'), Decimal('8.0'), Decimal('9.0'), Decimal('7.4'), Decimal('7.5'), Decimal('8.0'), Decimal('8.5'), Decimal('11.5'), Decimal('10.7')],
    '辅食增长型': [Decimal('6.8'), Decimal('6.0'), Decimal('7.8'), Decimal('7.3'), Decimal('7.8'), Decimal('9.2'), Decimal('7.6'), Decimal('7.7'), Decimal('8.3'), Decimal('9.0'), Decimal('12.4'), Decimal('10.1')],
    '耐用品礼赠型': [Decimal('7.0'), Decimal('6.0'), Decimal('8.0'), Decimal('7.5'), Decimal('8.2'), Decimal('9.3'), Decimal('7.8'), Decimal('7.8'), Decimal('8.4'), Decimal('8.7'), Decimal('12.0'), Decimal('9.3')],
}


def D(x):
    return Decimal(str(x))


def q2(x):
    return D(x).quantize(CENT)


def xr(x):
    """Excel value: integral Decimal -> int, otherwise float."""
    x = D(x)
    if x == x.to_integral_value():
        return int(x)
    return float(x)


def money0(x):
    return f"{D(x).quantize(D1, rounding=ROUND_HALF_UP):,}"


def money2(x):
    return f"{D(x).quantize(CENT, rounding=ROUND_HALF_UP):,}"


def num0(x):
    return f"{int(D(x)):,}"


def pct_value(num, den):
    return D(num) / D(den) * Decimal('100')


def pct1(x):
    return f"{D(x).quantize(Decimal('0.1'), rounding=ROUND_HALF_UP)}%"


def pct2(x):
    return f"{D(x).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)}%"


def pp1(x):
    return f"{D(x).quantize(Decimal('0.1'), rounding=ROUND_HALF_UP)}pct"


def write_table(ws, title, headers, rows, widths=None):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)
    return len(rows) + 3


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def md_table(headers, rows):
    lines = ['|' + '|'.join(headers) + '|', '|' + '|'.join(['---'] * len(headers)) + '|']
    for row in rows:
        lines.append('|' + '|'.join(str(x) for x in row) + '|')
    return '\n'.join(lines)


# ============ 基础输入 ============
# 年度目标与经营健康目标。金额单位：元；销量单位：件。
CATS = [
    {
        'key': 'DIAPER', 'code': 'C01', 'name': '纸尿裤', 'role': '引流', 'season_group': '耗材基准型',
        'base_gmv': Decimal('64000000'), 'target_volume': 600000, 'target_price': Decimal('120'),
        'target_uv': 6250000, 'target_orders': 250000, 'actual_uv': 5900000, 'actual_orders': 225000,
        'refund_cap': Decimal('4.5'), 'target_margin': Decimal('0.22'), 'target_sellthrough': Decimal('90.0'),
        'actual_margin': Decimal('0.232'), 'refund_units': 26000, 'ending_inventory': 82000,
    },
    {
        'key': 'MILK', 'code': 'C02', 'name': '奶粉', 'role': '利润', 'season_group': '耗材基准型',
        'base_gmv': Decimal('80000000'), 'target_volume': 400000, 'target_price': Decimal('240'),
        'target_uv': 5000000, 'target_orders': 200000, 'actual_uv': 5300000, 'actual_orders': 207000,
        'refund_cap': Decimal('3.0'), 'target_margin': Decimal('0.28'), 'target_sellthrough': Decimal('92.0'),
        'actual_margin': Decimal('0.224'), 'refund_units': 14904, 'ending_inventory': 28000,
    },
    {
        'key': 'FOOD', 'code': 'C03', 'name': '辅食', 'role': '利润', 'season_group': '辅食增长型',
        'base_gmv': Decimal('20000000'), 'target_volume': 300000, 'target_price': Decimal('80'),
        'target_uv': 4000000, 'target_orders': 180000, 'actual_uv': 4200000, 'actual_orders': 189000,
        'refund_cap': Decimal('3.5'), 'target_margin': Decimal('0.32'), 'target_sellthrough': Decimal('90.0'),
        'actual_margin': Decimal('0.328'), 'refund_units': 9450, 'ending_inventory': 18000,
    },
    {
        'key': 'WASH', 'code': 'C04', 'name': '洗护', 'role': '利润', 'season_group': '耗材基准型',
        'base_gmv': Decimal('15600000'), 'target_volume': 240000, 'target_price': Decimal('75'),
        'target_uv': 3200000, 'target_orders': 160000, 'actual_uv': 3100000, 'actual_orders': 150000,
        'refund_cap': Decimal('4.0'), 'target_margin': Decimal('0.38'), 'target_sellthrough': Decimal('90.0'),
        'actual_margin': Decimal('0.385'), 'refund_units': 8664, 'ending_inventory': 20000,
    },
    {
        'key': 'TOY', 'code': 'C05', 'name': '玩具', 'role': '清仓', 'season_group': '耐用品礼赠型',
        'base_gmv': Decimal('10500000'), 'target_volume': 120000, 'target_price': Decimal('100'),
        'target_uv': 2500000, 'target_orders': 100000, 'actual_uv': 2800000, 'actual_orders': 108000,
        'refund_cap': Decimal('5.0'), 'target_margin': Decimal('0.30'), 'target_sellthrough': Decimal('85.0'),
        'actual_margin': Decimal('0.246'), 'refund_units': 8190, 'ending_inventory': 42000,
    },
    {
        'key': 'TRAVEL', 'code': 'C06', 'name': '出行装备', 'role': '形象', 'season_group': '耐用品礼赠型',
        'base_gmv': Decimal('24000000'), 'target_volume': 75000, 'target_price': Decimal('400'),
        'target_uv': 1250000, 'target_orders': 50000, 'actual_uv': 1400000, 'actual_orders': 56000,
        'refund_cap': Decimal('4.0'), 'target_margin': Decimal('0.35'), 'target_sellthrough': Decimal('90.0'),
        'actual_margin': Decimal('0.361'), 'refund_units': 2475, 'ending_inventory': 7000,
    },
]
CAT = {c['key']: c for c in CATS}

# 月度实际明细。价格为月内加权成交均价。促销深度/缺货率/竞品价格指数均为百分数数值。
MONTHLY = {
    'DIAPER': {
        'volume': [46000, 38000, 45000, 42000, 44000, 52000, 40000, 39000, 41000, 43000, 55000, 35000],
        'asp': [Decimal('119'), Decimal('118'), Decimal('120'), Decimal('120'), Decimal('121'), Decimal('116'), Decimal('122'), Decimal('123'), Decimal('124'), Decimal('124'), Decimal('119'), Decimal('125')],
        'promo_depth': [3, 2, 5, 3, 4, 12, 3, 3, 6, 5, 14, 9],
        'stockout': [Decimal('0.03'), Decimal('0.02'), Decimal('0.03'), Decimal('0.03'), Decimal('0.03'), Decimal('0.05'), Decimal('0.05'), Decimal('0.06'), Decimal('0.06'), Decimal('0.10'), Decimal('0.18'), Decimal('0.12')],
        'comp_index': [101, 101, 100, 99, 99, 97, 98, 98, 98, 96, 94, 96],
        'events': ['', '', '', '', '', '', 'EV-D01', '', '', 'EV-D02', 'EV-D02/EV-D03', 'EV-D02'],
    },
    'MILK': {
        'volume': [32000, 28000, 33000, 31000, 34000, 39000, 33000, 32000, 34000, 35000, 41000, 42000],
        'asp': [Decimal('235'), Decimal('235'), Decimal('232'), Decimal('230'), Decimal('226'), Decimal('215'), Decimal('220'), Decimal('212'), Decimal('208'), Decimal('200'), Decimal('195'), Decimal('198')],
        'promo_depth': [3, 3, 5, 3, 4, 12, 4, 7, 9, 11, 16, 13],
        'stockout': [Decimal('0.01'), Decimal('0.01'), Decimal('0.01'), Decimal('0.01'), Decimal('0.01'), Decimal('0.02'), Decimal('0.02'), Decimal('0.02'), Decimal('0.02'), Decimal('0.02'), Decimal('0.03'), Decimal('0.02')],
        'comp_index': [99, 99, 98, 98, 97, 96, 96, 95, 94, 93, 92, 94],
        'events': ['', '', '', '', '', 'EV-M01', '', 'EV-M02', 'EV-M02', 'EV-M02', 'EV-M02', 'EV-M02'],
    },
    'FOOD': {
        'volume': [22000, 20000, 24000, 23000, 25000, 30000, 26000, 27000, 28000, 29000, 36000, 25000],
        'asp': [Decimal('79'), Decimal('78'), Decimal('80'), Decimal('80'), Decimal('81'), Decimal('78'), Decimal('82'), Decimal('82'), Decimal('83'), Decimal('83'), Decimal('80'), Decimal('84')],
        'promo_depth': [3, 2, 5, 3, 4, 10, 3, 3, 5, 4, 12, 7],
        'stockout': [Decimal('0.01'), Decimal('0.01'), Decimal('0.02'), Decimal('0.02'), Decimal('0.02'), Decimal('0.03'), Decimal('0.02'), Decimal('0.02'), Decimal('0.02'), Decimal('0.02'), Decimal('0.03'), Decimal('0.02')],
        'comp_index': [102, 102, 101, 101, 100, 99, 100, 100, 99, 99, 98, 99],
        'events': ['', '', 'EV-F01', '', '', 'EV-F01', '', '', '', '', '', ''],
    },
    'WASH': {
        'volume': [18000, 16000, 19000, 18000, 19000, 23000, 18000, 18000, 19000, 20000, 25000, 15000],
        'asp': [Decimal('74'), Decimal('73'), Decimal('75'), Decimal('75'), Decimal('76'), Decimal('72'), Decimal('77'), Decimal('77'), Decimal('78'), Decimal('78'), Decimal('74'), Decimal('80')],
        'promo_depth': [3, 2, 5, 3, 4, 11, 3, 3, 5, 4, 13, 7],
        'stockout': [Decimal('0.02'), Decimal('0.02'), Decimal('0.02'), Decimal('0.03'), Decimal('0.03'), Decimal('0.04'), Decimal('0.03'), Decimal('0.03'), Decimal('0.03'), Decimal('0.03'), Decimal('0.04'), Decimal('0.03')],
        'comp_index': [100, 100, 100, 99, 99, 98, 99, 99, 99, 98, 97, 98],
        'events': ['', '', '', 'EV-W01', 'EV-W01', '', '', '', '', '', '', ''],
    },
    'TOY': {
        'volume': [8000, 7000, 9000, 9000, 10000, 13000, 9000, 10000, 11000, 12000, 16000, 12000],
        'asp': [Decimal('102'), Decimal('102'), Decimal('101'), Decimal('100'), Decimal('100'), Decimal('96'), Decimal('97'), Decimal('96'), Decimal('95'), Decimal('94'), Decimal('90'), Decimal('93')],
        'promo_depth': [4, 3, 6, 4, 5, 13, 5, 6, 10, 12, 18, 12],
        'stockout': [Decimal('0.02'), Decimal('0.02'), Decimal('0.02'), Decimal('0.02'), Decimal('0.02'), Decimal('0.03'), Decimal('0.03'), Decimal('0.03'), Decimal('0.04'), Decimal('0.04'), Decimal('0.05'), Decimal('0.04')],
        'comp_index': [100, 100, 100, 99, 99, 98, 99, 98, 97, 96, 95, 96],
        'events': ['', '', '', '', '', '', '', '', 'EV-T01', 'EV-T01', 'EV-T01', 'EV-T01'],
    },
    'TRAVEL': {
        'volume': [5200, 4500, 5800, 6000, 6500, 8200, 6300, 6400, 6800, 7100, 10000, 9700],
        'asp': [Decimal('398'), Decimal('395'), Decimal('400'), Decimal('402'), Decimal('405'), Decimal('390'), Decimal('406'), Decimal('408'), Decimal('410'), Decimal('412'), Decimal('398'), Decimal('418')],
        'promo_depth': [3, 2, 5, 3, 4, 10, 3, 3, 5, 4, 11, 6],
        'stockout': [Decimal('0.01'), Decimal('0.01'), Decimal('0.02'), Decimal('0.02'), Decimal('0.02'), Decimal('0.03'), Decimal('0.02'), Decimal('0.02'), Decimal('0.02'), Decimal('0.02'), Decimal('0.03'), Decimal('0.02')],
        'comp_index': [103, 103, 102, 102, 101, 100, 101, 101, 100, 100, 99, 100],
        'events': ['', '', '', '', '', '', '', '', 'EV-TR01', 'EV-TR01', 'EV-TR01', ''],
    },
}

# 纸尿裤尺码库存结构：销售占比来自全年尺码销售拆分，期末库存总和必须等于附件02期末库存。
DIAPER_SIZE_ROWS = [
    ('S', Decimal('10.0'), 18000),
    ('M', Decimal('24.0'), 24000),
    ('L', Decimal('30.0'), 9000),
    ('XL', Decimal('26.0'), 12000),
    ('XXL', Decimal('10.0'), 19000),
]

EVENTS = [
    ('EV-D01', '纸尿裤', '2025-07', '提价与成本传导', '7月起纸尿裤成交均价较6月大促价上移，非大促月价格中枢从121元附近升至122~124元。', '附件04月度均价；附件03 VP-008', '事实'),
    ('EV-D02', '纸尿裤', '2025-10~12', '结构性缺货', '10/11/12月缺货率10%/18%/12%，缺货损失4,778/12,073/4,773件；高需求L/XL库存覆盖偏低。', '附件04缺货率；附件05尺码库存结构', '事实+计算'),
    ('EV-D03', '纸尿裤', '2025-11', '竞品促销压制', '11月竞品价格指数降至94，竞品均价低于棉朵；同期双11目标权重最高。', '附件04竞品价格指数', '事实'),
    ('EV-M01', '奶粉', '2025-06', '618价格试探', '618月成交均价降至215元，低于目标均价240元；大促以价换量首次明显化。', '附件04月度均价', '事实'),
    ('EV-M02', '奶粉', '2025-08~12', '跨境价格战', '竞品价格指数8月95、9月94、10月93、11月92；棉朵成交均价由7月220元降至11月195元。', '附件04竞品价格指数；附件05价格战证据', '事实+推断'),
    ('EV-F01', '辅食', '2025-03/06', '有机辅食新品放量', '3月新品上架并完成首轮复购，6月大促放量；全年销量超过目标15,000件。', '附件04月度销量；附件02年度实际', '事实+推断'),
    ('EV-W01', '洗护', '2025-04~05', '包装切换过渡', '新包装切换期间老规格清仓、新规格爬坡，4~5月销量未形成持续增量。', '附件04月度明细', '推断'),
    ('EV-T01', '玩具', '2025-09~12', '清仓降价', '9~11月均价95/94/90元，促销深度10%/12%/18%；期末库存42,000件且退款率6.5%。', '附件04月度明细；附件02健康指标', '事实+计算'),
    ('EV-TR01', '出行装备', '2025-09~11', '新款推车与门店体验联动', '9~11月销量6,800/7,100/10,000件，门店体验与线上成交联动带动超额。', '附件04月度销量', '事实+推断'),
]


def allocate_monthly_target(annual_target, weights):
    raw = [D(annual_target) * w / sum(weights) for w in weights]
    floors = [int(x.to_integral_value(rounding=ROUND_FLOOR)) for x in raw]
    residual = int(D(annual_target) - sum(floors))
    order = sorted(range(12), key=lambda i: raw[i] - floors[i], reverse=True)
    out = floors[:]
    for i in order[:residual]:
        out[i] += 1
    return out, [w / sum(weights) * Decimal('100') for w in weights]


# ============ 计算层 ============
def compute():
    for c in CATS:
        c['target_gmv'] = D(c['target_volume']) * c['target_price']
        c['target_growth_pct'] = pct_value(c['target_gmv'] - c['base_gmv'], c['base_gmv'])
        c['target_cvr_pct'] = pct_value(c['target_orders'], c['target_uv'])
        c['target_aov'] = c['target_gmv'] / D(c['target_orders'])

        m = MONTHLY[c['key']]
        c['monthly_gmv'] = [D(v) * p for v, p in zip(m['volume'], m['asp'])]
        c['actual_volume'] = sum(m['volume'])
        c['actual_gmv'] = sum(c['monthly_gmv'], D0)
        c['actual_asp'] = c['actual_gmv'] / D(c['actual_volume'])
        c['actual_cvr_pct'] = pct_value(c['actual_orders'], c['actual_uv'])
        c['actual_aov'] = c['actual_gmv'] / D(c['actual_orders'])

        weights = [b * p for b, p in zip(SEASON_GROUPS[c['season_group']], PROMO_WEIGHTS)]
        c['monthly_target_gmv'], c['monthly_weight_pct'] = allocate_monthly_target(c['target_gmv'], weights)
        c['monthly_diff'] = [D(a) - D(t) for a, t in zip(c['monthly_gmv'], c['monthly_target_gmv'])]
        assert sum(c['monthly_target_gmv']) == int(c['target_gmv'])
        assert sum(c['monthly_gmv'], D0) == c['actual_gmv']

        c['diff_gmv'] = c['actual_gmv'] - c['target_gmv']
        c['diff_rate_pct'] = pct_value(c['diff_gmv'], c['target_gmv'])
        c['volume_diff'] = c['actual_volume'] - c['target_volume']
        c['volume_diff_rate_pct'] = pct_value(c['volume_diff'], c['target_volume'])
        c['asp_diff'] = c['actual_asp'] - c['target_price']
        c['asp_diff_rate_pct'] = c['asp_diff'] / c['target_price'] * Decimal('100')
        c['volume_contrib'] = D(c['actual_volume'] - c['target_volume']) * c['target_price']
        c['price_contrib'] = c['actual_gmv'] - c['target_price'] * D(c['actual_volume'])
        assert c['volume_contrib'] + c['price_contrib'] == c['diff_gmv']
        denom = abs(c['volume_contrib']) + abs(c['price_contrib'])
        c['volume_share_pct'] = abs(c['volume_contrib']) / denom * Decimal('100')
        c['price_share_pct'] = abs(c['price_contrib']) / denom * Decimal('100')
        c['dominant'] = '销量' if abs(c['volume_contrib']) >= abs(c['price_contrib']) else '均价'
        c['hedge'] = (c['volume_contrib'] > 0 > c['price_contrib']) or (c['volume_contrib'] < 0 < c['price_contrib'])
        dr = c['diff_rate_pct']
        if dr >= Decimal('5'):
            c['grade'] = '超额'
        elif dr >= Decimal('-5'):
            c['grade'] = '基本达标'
        elif dr >= Decimal('-10'):
            c['grade'] = '轻微未达'
        else:
            c['grade'] = '显著未达'

        c['refund_rate_pct'] = pct_value(c['refund_units'], c['actual_volume'])
        c['refund_over'] = c['refund_rate_pct'] > c['refund_cap']
        c['target_gp'] = c['target_gmv'] * c['target_margin']
        c['actual_gp'] = c['actual_gmv'] * c['actual_margin']
        c['gp_diff'] = c['actual_gp'] - c['target_gp']
        c['margin_pp'] = (c['actual_margin'] - c['target_margin']) * Decimal('100')
        c['sellthrough_pct'] = pct_value(c['actual_volume'], c['actual_volume'] + c['ending_inventory'])
        c['sellthrough_gap'] = c['sellthrough_pct'] - c['target_sellthrough']

        losses = []
        for vol, rate in zip(m['volume'], m['stockout']):
            loss = D(vol) / (D1 - rate) - D(vol)
            losses.append(int(loss.quantize(D1, rounding=ROUND_HALF_UP)))
        c['stockout_losses'] = losses
        c['stockout_loss_units'] = sum(losses)

    total = {
        'target_gmv': sum((c['target_gmv'] for c in CATS), D0),
        'actual_gmv': sum((c['actual_gmv'] for c in CATS), D0),
        'target_volume': sum(c['target_volume'] for c in CATS),
        'actual_volume': sum(c['actual_volume'] for c in CATS),
        'target_uv': sum(c['target_uv'] for c in CATS),
        'actual_uv': sum(c['actual_uv'] for c in CATS),
        'target_orders': sum(c['target_orders'] for c in CATS),
        'actual_orders': sum(c['actual_orders'] for c in CATS),
        'refund_units': sum(c['refund_units'] for c in CATS),
        'target_gp': sum((c['target_gp'] for c in CATS), D0),
        'actual_gp': sum((c['actual_gp'] for c in CATS), D0),
    }
    total['diff_gmv'] = total['actual_gmv'] - total['target_gmv']
    total['diff_rate_pct'] = pct_value(total['diff_gmv'], total['target_gmv'])
    total['volume_diff_rate_pct'] = pct_value(total['actual_volume'] - total['target_volume'], total['target_volume'])
    total['uv_diff_rate_pct'] = pct_value(total['actual_uv'] - total['target_uv'], total['target_uv'])
    total['order_diff_rate_pct'] = pct_value(total['actual_orders'] - total['target_orders'], total['target_orders'])
    total['target_cvr_pct'] = pct_value(total['target_orders'], total['target_uv'])
    total['actual_cvr_pct'] = pct_value(total['actual_orders'], total['actual_uv'])
    total['target_aov'] = total['target_gmv'] / D(total['target_orders'])
    total['actual_aov'] = total['actual_gmv'] / D(total['actual_orders'])
    total['aov_diff_rate_pct'] = (total['actual_aov'] / total['target_aov'] - D1) * Decimal('100')
    total['gp_diff'] = total['actual_gp'] - total['target_gp']
    total['gp_diff_rate_pct'] = pct_value(total['gp_diff'], total['target_gp'])
    total['refund_rate_pct'] = pct_value(total['refund_units'], total['actual_volume'])
    total['negative_gap_total'] = sum((c['diff_gmv'] for c in CATS if c['diff_gmv'] < 0), D0)
    total['positive_offset_total'] = sum((c['diff_gmv'] for c in CATS if c['diff_gmv'] > 0), D0)
    assert total['negative_gap_total'] + total['positive_offset_total'] == total['diff_gmv']
    return total


TOTAL = compute()


def cat_by_key(key):
    return CAT[key]


def period_sum(c, start, end, field):
    if field == 'target':
        return sum((D(x) for x in c['monthly_target_gmv'][start:end]), D0)
    return sum((D(x) for x in c['monthly_gmv'][start:end]), D0)


def enrich_deep_dive():
    d = cat_by_key('DIAPER')
    d['q4_target'] = period_sum(d, 9, 12, 'target')
    d['q4_actual'] = period_sum(d, 9, 12, 'actual')
    d['q4_gap'] = d['q4_actual'] - d['q4_target']
    d['q4_gap_share_pct'] = d['q4_gap'] / d['diff_gmv'] * Decimal('100')
    d['stockout_gap_share_pct'] = D(d['stockout_loss_units']) / abs(D(d['volume_diff'])) * Decimal('100')
    d['stockout_loss_gmv'] = D(d['stockout_loss_units']) * d['target_price']
    d['remaining_gap_units'] = abs(d['volume_diff']) - d['stockout_loss_units']
    d['oct_gap'] = d['monthly_diff'][9]
    d['nov_gap'] = d['monthly_diff'][10]
    d['dec_gap'] = d['monthly_diff'][11]

    milk = cat_by_key('MILK')
    milk['h1_diff'] = period_sum(milk, 0, 6, 'actual') - period_sum(milk, 0, 6, 'target')
    milk['h2_diff'] = period_sum(milk, 6, 12, 'actual') - period_sum(milk, 6, 12, 'target')
    milk['q4_gap'] = period_sum(milk, 9, 12, 'actual') - period_sum(milk, 9, 12, 'target')
    milk['nov_vs_jan_drop_pct'] = (MONTHLY['MILK']['asp'][10] / MONTHLY['MILK']['asp'][0] - D1) * Decimal('100')

    toy = cat_by_key('TOY')
    toy['sep_nov_asp_drop_pct'] = (MONTHLY['TOY']['asp'][10] / MONTHLY['TOY']['asp'][8] - D1) * Decimal('100')


enrich_deep_dive()

DIAPER_INV_TOTAL = sum(x[2] for x in DIAPER_SIZE_ROWS)
assert DIAPER_INV_TOTAL == CAT['DIAPER']['ending_inventory']
DIAPER_LXL_DEMAND_SHARE = sum(x[1] for x in DIAPER_SIZE_ROWS if x[0] in ('L', 'XL'))
DIAPER_LXL_INV_SHARE = pct_value(sum(x[2] for x in DIAPER_SIZE_ROWS if x[0] in ('L', 'XL')), DIAPER_INV_TOTAL)
assert DIAPER_LXL_DEMAND_SHARE == Decimal('56.0')


# ============ 文本表 ============
def build_tables():
    target_rows = []
    for c in CATS:
        share = pct_value(c['target_gmv'], TOTAL['target_gmv'])
        target_rows.append([c['name'], c['role'], money0(c['base_gmv']), pct2(c['target_growth_pct']), num0(c['target_volume']), money2(c['target_price']), money0(c['target_gmv']), pct1(share)])
    target_rows.append(['合计', '-', money0(sum((c['base_gmv'] for c in CATS), D0)), '-', num0(TOTAL['target_volume']), '-', money0(TOTAL['target_gmv']), '100.0%'])

    overview_rows = []
    for c in CATS:
        overview_rows.append([c['name'], c['role'], money0(c['target_gmv']), money0(c['actual_gmv']), money0(c['diff_gmv']), pct1(c['diff_rate_pct']), num0(c['volume_diff']), money2(c['asp_diff']), c['grade']])

    vp_rows = []
    for c in CATS:
        check = c['volume_contrib'] + c['price_contrib'] - c['diff_gmv']
        vp_rows.append([c['name'], money0(c['volume_contrib']), money0(c['price_contrib']), money0(check), pct1(c['volume_share_pct']), pct1(c['price_share_pct']), c['dominant'], '是' if c['hedge'] else '否'])

    funnel_rows = []
    for c in CATS:
        funnel_rows.append([c['name'], num0(c['target_uv']), num0(c['target_orders']), pct2(c['target_cvr_pct']), money2(c['target_aov']), num0(c['actual_uv']), num0(c['actual_orders']), pct2(c['actual_cvr_pct']), money2(c['actual_aov'])])
    funnel_rows.append(['合计', num0(TOTAL['target_uv']), num0(TOTAL['target_orders']), pct2(TOTAL['target_cvr_pct']), money2(TOTAL['target_aov']), num0(TOTAL['actual_uv']), num0(TOTAL['actual_orders']), pct2(TOTAL['actual_cvr_pct']), money2(TOTAL['actual_aov'])])

    health_rows = []
    for c in CATS:
        refund_flag = '超限' if c['refund_over'] else '达标'
        margin_flag = '预警' if c['margin_pp'] < 0 else '达标'
        st_flag = '预警' if c['sellthrough_pct'] < c['target_sellthrough'] else '达标'
        health_rows.append([c['name'], f"{pct1(c['refund_rate_pct'])}/{pct1(c['refund_cap'])}", refund_flag, f"{pct1(c['actual_margin'] * 100)}/{pct1(c['target_margin'] * 100)}", pp1(c['margin_pp']), margin_flag, f"{pct1(c['sellthrough_pct'])}/{pct1(c['target_sellthrough'])}", st_flag])

    d = CAT['DIAPER']
    recovery70 = int((D(d['stockout_loss_units']) * Decimal('0.70')).quantize(D1, rounding=ROUND_HALF_UP))
    action_rows = [
        ['纸尿裤', '引流', '尺码级S&OP重排：L/XL安全库存提高到6~8周，S/XXL压降到8周内；双11前锁量并设置缺货预警', '供应链计划专员+店铺运营经理', '2026-03滚动复盘', f'缺货率≤5%；L/XL覆盖6~8周；至少恢复缺货损失70%即{num0(recovery70)}件', '先修复引流供给，再恢复增长目标'],
        ['奶粉', '利润', '设置价盘闸门：低值跨境套组与国产高毛利系列分层，平台补贴须按毛利ROI审批', '海外运营经理+财务BP', '2026-02起逐月', '月均价≥225元；毛利率≥26.0%；价贡献不得继续为负', '未达价盘守线前不追加低价放量'],
        ['玩具', '清仓', '停止全品平均降价，按库龄分层清仓；以奶粉/辅食连带搭售替代单纯低价', '品类运营经理', '2026-01~06', '售罄率≥85%；退款率≤5.0%；期末库存≤20,000件', '清仓目标必须绑定库存、退款和价贡献'],
        ['辅食', '利润', '保留有机新品复购链路，按月龄段扩展组合装；大促前锁定产能', '品类运营经理+供应链计划专员', '2026-03/06节点', '复购率不下降；618/双11缺货率≤3%', '可承接正增长但不得牺牲履约'],
        ['洗护', '利润', '完成新旧包装切换复盘，统一规格价格带并压缩低效SKU', '品类运营经理', '2026-02', 'GMV差异率回到0%以上；毛利率不低于38.0%', '维持利润品类定位'],
        ['出行装备', '形象', '放大门店体验+线上成交闭环，保持新款推车溢价，不用低价冲量', '线下门店运营+品类运营经理', '2026-Q2', '均价不低于400元；退款率≤4.0%；毛利率≥35.0%', '增长目标必须保护形象与溢价'],
    ]

    audit_rows = [
        ['目标GMV=销量×均价', '6/6品类通过', '最大差额0元'],
        ['月度目标合计=年度目标', '6/6品类通过', '最大差额0元'],
        ['月度实际GMV合计=年度实际GMV', '6/6品类通过', '最大差额0元'],
        ['量贡献+价贡献=GMV差异', '6/6品类通过', '最大差额0元'],
        ['GMV=UV×CVR×AOV', '目标/实际合计均通过', '差额0元'],
        ['品类合计=总盘', '通过', f"目标{money0(TOTAL['target_gmv'])}元；实际{money0(TOTAL['actual_gmv'])}元"],
    ]

    return {
        'TARGET_BASIS_TABLE': md_table(['品类', '角色', '2024基数GMV(元)', '目标增长率', '目标销量(件)', '目标均价(元)', '目标GMV(元)', '目标占比'], target_rows),
        'CATEGORY_OVERVIEW_TABLE': md_table(['品类', '角色', '目标GMV(元)', '实际GMV(元)', '差异额(元)', '差异率', '销量差(件)', '均价差(元)', '分级'], overview_rows),
        'VP_DECOMP_TABLE': md_table(['品类', '量贡献(元)', '价贡献(元)', '闭合校验差(元)', '量贡献占比', '价贡献占比', '主因', '量价对冲'], vp_rows),
        'FUNNEL_TABLE': md_table(['品类', '目标UV', '目标订单', '目标CVR', '目标AOV(元)', '实际UV', '实际订单', '实际CVR', '实际AOV(元)'], funnel_rows),
        'HEALTH_TABLE': md_table(['品类', '退款率/上限', '退款判定', '毛利率实际/目标', '毛利率差', '毛利判定', '售罄率/目标', '库存判定'], health_rows),
        'ACTION_TABLE': md_table(['品类', '角色', '行动', '责任', '验证周期', '量化闸门', '2026目标修订启示'], action_rows),
        'AUDIT_TABLE': md_table(['校验项', '结果', '证据/差额'], audit_rows),
    }


TABLES = build_tables()


# ============ 附件 ============
def build_attachment1():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '年度目标总表'
    rows = []
    for c in CATS:
        rows.append((c['code'], c['name'], c['role'], c['season_group'], xr(c['base_gmv']), float(c['target_growth_pct']), c['target_volume'], xr(c['target_price']), xr(c['target_gmv']), float(pct_value(c['target_gmv'], TOTAL['target_gmv'])), c['target_uv'], c['target_orders'], float(c['target_cvr_pct']), float(c['target_aov']), float(c['refund_cap']), float(c['target_margin'] * 100), float(c['target_sellthrough'])))
    rows.append(('TOTAL', '合计', '-', '-', xr(sum((c['base_gmv'] for c in CATS), D0)), '', TOTAL['target_volume'], '', xr(TOTAL['target_gmv']), 100.0, TOTAL['target_uv'], TOTAL['target_orders'], float(TOTAL['target_cvr_pct']), float(TOTAL['target_aov']), '', '', ''))
    write_table(ws, '附件01-1 2025年度品类目标总表（金额单位：元）', ['品类代码', '品类', '角色', '季节组', '2024基数GMV', '目标增长率%', '目标销量(件)', '目标均价', '目标GMV', '目标GMV占比%', '目标UV', '目标订单', '目标CVR%', '目标AOV', '退款率上限%', '目标毛利率%', '目标售罄率%'], rows, [10, 14, 10, 16, 16, 14, 14, 12, 16, 14, 14, 12, 12, 12, 14, 14, 14])

    ws = wb.create_sheet('季节权重参数')
    rows = []
    for group, base in SEASON_GROUPS.items():
        for i in range(12):
            rows.append((group, MONTH_NAMES[i], PROMO_EVENTS[i], float(base[i]), float(PROMO_WEIGHTS[i])))
    write_table(ws, '附件01-2 季节指数与大促权重参数', ['季节组', '月份', '节点', '基础季节指数', '大促权重'], rows, [18, 10, 18, 16, 14])

    ws = wb.create_sheet('月度目标拆解')
    rows = []
    for c in CATS:
        base = SEASON_GROUPS[c['season_group']]
        for i in range(12):
            rows.append((c['code'], c['name'], MONTH_NAMES[i], PROMO_EVENTS[i], c['season_group'], float(base[i]), float(PROMO_WEIGHTS[i]), float(c['monthly_weight_pct'][i]), c['monthly_target_gmv'][i]))
    write_table(ws, '附件01-3 2025月度目标拆解（整数元分摊）', ['品类代码', '品类', '月份', '节点', '季节组', '基础季节指数', '大促权重', '归一化权重%', '月度目标GMV'], rows, [10, 14, 10, 18, 16, 16, 12, 16, 18])

    ws = wb.create_sheet('目标勾稽校验')
    rows = []
    for c in CATS:
        rows.append((c['name'], xr(D(c['target_volume']) * c['target_price']), xr(c['target_gmv']), 0, sum(c['monthly_target_gmv']), xr(c['target_gmv'] - sum(c['monthly_target_gmv'])), '通过'))
    write_table(ws, '附件01-4 年度目标勾稽校验', ['品类', '销量×均价', '年度目标GMV', '公式差额', '月度目标合计', '月度-年度差额', '结论'], rows, [14, 18, 18, 12, 18, 16, 12])
    save_wb(wb, os.path.join(ATT, '附件01_2025年度品类目标与季节权重.xlsx'))


def build_attachment2():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '年度实际总表'
    rows = []
    for c in CATS:
        rows.append((c['code'], c['name'], c['actual_volume'], xr(c['actual_gmv']), float(c['actual_asp']), c['actual_uv'], c['actual_orders'], float(c['actual_cvr_pct']), float(c['actual_aov']), c['refund_units'], float(c['refund_rate_pct']), float(c['actual_margin'] * 100), xr(c['actual_gp']), c['ending_inventory'], float(c['sellthrough_pct'])))
    rows.append(('TOTAL', '合计', TOTAL['actual_volume'], xr(TOTAL['actual_gmv']), float(TOTAL['actual_gmv'] / D(TOTAL['actual_volume'])), TOTAL['actual_uv'], TOTAL['actual_orders'], float(TOTAL['actual_cvr_pct']), float(TOTAL['actual_aov']), TOTAL['refund_units'], float(TOTAL['refund_rate_pct']), '', xr(TOTAL['actual_gp']), '', ''))
    write_table(ws, '附件02-1 2025年度品类实际经营数据（GMV为退款前成交口径）', ['品类代码', '品类', '实际销量(件)', '实际GMV', '实际均价', '实际UV', '实际订单', '实际CVR%', '实际AOV', '退款件数', '退款率%', '实际毛利率%', '实际毛利', '期末库存(件)', '售罄率%'], rows, [10, 14, 15, 16, 12, 14, 12, 12, 12, 12, 12, 14, 16, 15, 12])

    ws = wb.create_sheet('目标对比摘要')
    rows = []
    for c in CATS:
        rows.append((c['name'], xr(c['target_gmv']), xr(c['actual_gmv']), xr(c['diff_gmv']), float(c['diff_rate_pct']), c['target_volume'], c['actual_volume'], c['volume_diff'], float(c['target_price']), float(c['actual_asp']), float(c['asp_diff']), c['grade']))
    write_table(ws, '附件02-2 年度目标与实际对比摘要', ['品类', '目标GMV', '实际GMV', 'GMV差异', '差异率%', '目标销量', '实际销量', '销量差', '目标均价', '实际均价', '均价差', '初步分级'], rows, [14, 16, 16, 16, 12, 13, 13, 12, 12, 12, 12, 14])

    ws = wb.create_sheet('口径备注')
    rows = [
        ('GMV口径', 'GMV为付款成功口径的退款前成交额，不扣减退款；退款率作为健康指标单独核验。'),
        ('销量口径', '销量为成交商品件数，不是订单数；一单多件时销量大于订单数。'),
        ('均价口径', '年度实际均价=年度实际GMV/年度实际销量；月度均价为月内加权成交均价。'),
        ('漏斗口径', 'CVR=订单/UV；AOV=GMV/订单；GMV=UV×CVR×AOV。'),
        ('售罄率口径', '售罄率=实际销量/(实际销量+期末库存)。该口径用于年度复盘，不替代周转天数。'),
        ('毛利口径', '毛利=GMV×毛利率；毛利率已扣除平台佣金、采购成本和显性补贴，未扣除固定人力。'),
    ]
    write_table(ws, '附件02-3 指标口径备注', ['指标', '说明'], rows, [18, 110])
    save_wb(wb, os.path.join(ATT, '附件02_2025年度品类实际经营数据.xlsx'))


def build_attachment3():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'VP规则全集'
    rows = [
        ('VP-001', 'GMV口径还原', 'GMV为退款前成交额；年度均价=年度GMV/年度销量；销量为商品件数。', '所有差异计算前置', '不得用净销售额或退款后GMV'),
        ('VP-002', '目标季节拆解', '月度权重=基础季节指数×大促权重；归一化后乘年度目标，按整数元分摊；12个月合计=年度目标。', '校验月度目标', '不得以单月表现直接年化'),
        ('VP-003', '达标分级', '差异率≥+5%超额；-5%≤差异率<+5%基本达标；-10%≤差异率<-5%轻微未达；差异率<-10%显著未达。', '品类分级', '边界值按包含关系执行'),
        ('VP-004', '量价拆解', '量贡献=(实际销量-目标销量)×目标均价；价贡献=(实际均价-目标均价)×实际销量；二者合计=GMV差异。', '核心分解', '实际均价用GMV/销量未舍入值'),
        ('VP-005', '主因与对冲', '贡献占比=|单项贡献|/(|量贡献|+|价贡献|)；占比较高者为主因；量、价符号相反标记对冲。', '归因排序', '不得只看差异率大小'),
        ('VP-006', '漏斗双口径', 'CVR=订单/UV；AOV=GMV/订单；GMV=UV×CVR×AOV。漏斗用于成交效率交叉验证。', '双口径核验', '不得用漏斗替代品类量价拆解'),
        ('VP-007', '健康指标', '退款率=退款件数/实际销量；售罄率=实际销量/(实际销量+期末库存)；毛利=GMV×毛利率。', '健康核验', '退款不得冲减GMV'),
        ('VP-008', '异常深挖触发', '满足任一条件即触发：显著未达；或量/价贡献绝对值≥500万元且方向相反；或均价降幅≥5%；或退款率超限且GMV质量存疑。缺货损失=实际销量/(1-缺货率)-实际销量，逐月计算。', '深挖范围', '证据须区分事实、计算、推断'),
        ('VP-009', '行动闭环', '行动须符合品类角色：引流看供给与流量、利润看价盘与毛利、清仓看售罄与退款、形象看溢价与体验。', '行动审议', '禁止空泛动词'),
        ('VP-010', '输出审计', '报告须含复盘总览、量价拆解、异常深挖、健康核验、行动与目标修订启示、口径核验。', '交付验收', '数字必须可回表复算'),
    ]
    write_table(ws, '附件03-1 年度复盘口径与判定规则VP-001~010', ['规则编号', '规则名称', '公式/判定标准', '用途', '边界'], rows, [12, 18, 90, 20, 46])

    ws = wb.create_sheet('异常触发矩阵')
    rows = []
    for c in CATS:
        triggers = []
        if c['grade'] == '显著未达':
            triggers.append('显著未达')
        if abs(c['volume_contrib']) >= Decimal('5000000') and abs(c['price_contrib']) >= Decimal('5000000') and c['hedge']:
            triggers.append('量价大额对冲')
        if c['asp_diff_rate_pct'] <= Decimal('-5'):
            triggers.append('均价降幅≥5%')
        if c['refund_over']:
            triggers.append('退款率超限')
        rows.append((c['name'], c['grade'], float(c['diff_rate_pct']), xr(c['volume_contrib']), xr(c['price_contrib']), float(c['asp_diff_rate_pct']), float(c['refund_rate_pct']), '；'.join(triggers) if triggers else '未触发', '是' if triggers else '否'))
    write_table(ws, '附件03-2 异常触发矩阵', ['品类', '分级', 'GMV差异率%', '量贡献', '价贡献', '均价差异率%', '退款率%', '触发条件', '是否深挖'], rows, [14, 12, 14, 16, 16, 14, 12, 40, 12])

    ws = wb.create_sheet('指标字典')
    rows = [
        ('竞品价格指数', '竞品成交均价/棉朵成交均价×100；低于100表示竞品更便宜。'),
        ('促销深度', '月度成交价相对吊牌/常规价的综合折扣深度，单位为%。'),
        ('缺货率', '当月核心SKU缺货时长加权占比；用于估算缺货损失，不等同全部销量缺口。'),
        ('量价贡献', '贡献额为GMV金额，不是百分比；正负号必须保留。'),
        ('毛利差异', '实际毛利-目标毛利；用于判断利润质量，不与GMV差异互相替代。'),
    ]
    write_table(ws, '附件03-3 指标字典', ['指标', '定义'], rows, [20, 110])
    save_wb(wb, os.path.join(ATT, '附件03_年度复盘口径与判定规则VP001-010.xlsx'))


def build_attachment4():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '月度经营明细'
    rows = []
    for c in CATS:
        m = MONTHLY[c['key']]
        for i in range(12):
            target = c['monthly_target_gmv'][i]
            actual = c['monthly_gmv'][i]
            rows.append((c['code'], c['name'], MONTH_NAMES[i], PROMO_EVENTS[i], target, xr(actual), xr(actual - D(target)), float(D(actual) / D(target) * 100), m['volume'][i], float(m['asp'][i]), m['promo_depth'][i], float(m['stockout'][i] * 100), c['stockout_losses'][i], m['comp_index'][i], m['events'][i]))
    write_table(ws, '附件04-1 2025年度品类×月度经营明细', ['品类代码', '品类', '月份', '节点', '月度目标GMV', '月度实际GMV', '月度差异', '达成率%', '实际销量(件)', '实际均价', '促销深度%', '缺货率%', '缺货损失(件)', '竞品价格指数', '关联事件'], rows, [10, 13, 9, 18, 16, 16, 16, 12, 14, 12, 12, 10, 14, 14, 20])

    ws = wb.create_sheet('月度汇总校验')
    rows = []
    for c in CATS:
        rows.append((c['name'], sum(c['monthly_target_gmv']), xr(c['target_gmv']), 0, xr(sum(c['monthly_gmv'], D0)), xr(c['actual_gmv']), 0, sum(c['stockout_losses']), '通过'))
    write_table(ws, '附件04-2 月度汇总与年度口径校验', ['品类', '月度目标合计', '年度目标GMV', '目标差额', '月度实际合计', '年度实际GMV', '实际差额', '缺货损失合计(件)', '结论'], rows, [14, 18, 18, 12, 18, 18, 12, 18, 10])
    save_wb(wb, os.path.join(ATT, '附件04_2025月度品类经营明细.xlsx'))


def build_attachment5():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '事件日志'
    dm = MONTHLY['DIAPER']
    mm0 = MONTHLY['MILK']
    tm0 = MONTHLY['TOY']
    trm = MONTHLY['TRAVEL']
    dc = CAT['DIAPER']
    mic = CAT['MILK']
    toc = CAT['TOY']
    dynamic_event_text = {
        'EV-D01': f"7月起纸尿裤成交均价较6月大促价上移，6/7月均价分别为{money0(dm['asp'][5])}/{money0(dm['asp'][6])}元。",
        'EV-D02': f"10/11/12月缺货率{pct1(dm['stockout'][9] * 100)}/{pct1(dm['stockout'][10] * 100)}/{pct1(dm['stockout'][11] * 100)}，缺货损失{num0(dc['stockout_losses'][9])}/{num0(dc['stockout_losses'][10])}/{num0(dc['stockout_losses'][11])}件；高需求L/XL库存覆盖偏低。",
        'EV-D03': f"11月竞品价格指数降至{dm['comp_index'][10]}，竞品均价低于棉朵；同期双11目标权重最高。",
        'EV-M01': f"618月成交均价降至{money0(mm0['asp'][5])}元，低于目标均价{money0(mic['target_price'])}元；大促以价换量首次明显化。",
        'EV-M02': f"竞品价格指数8~11月为{mm0['comp_index'][7]}/{mm0['comp_index'][8]}/{mm0['comp_index'][9]}/{mm0['comp_index'][10]}；棉朵成交均价由7月{money0(mm0['asp'][6])}元降至11月{money0(mm0['asp'][10])}元。",
        'EV-F01': f"3月新品上架并完成首轮复购，6月大促放量；全年销量超过目标{num0(CAT['FOOD']['volume_diff'])}件。",
        'EV-T01': f"9~11月均价{money0(tm0['asp'][8])}/{money0(tm0['asp'][9])}/{money0(tm0['asp'][10])}元，促销深度{tm0['promo_depth'][8]}%/{tm0['promo_depth'][9]}%/{tm0['promo_depth'][10]}%；期末库存{num0(toc['ending_inventory'])}件且退款率{pct1(toc['refund_rate_pct'])}。",
        'EV-TR01': f"9~11月销量{num0(trm['volume'][8])}/{num0(trm['volume'][9])}/{num0(trm['volume'][10])}件，门店体验与线上成交联动带动超额。",
    }
    event_rows = []
    for row in EVENTS:
        row = list(row)
        if row[0] in dynamic_event_text:
            row[4] = dynamic_event_text[row[0]]
        event_rows.append(tuple(row))
    write_table(ws, '附件05-1 品类事件与异常归因证据日志', ['事件编号', '品类', '时间窗', '事件类型', '证据描述', '证据位置', '证据性质'], event_rows, [12, 14, 16, 20, 90, 42, 16])

    ws = wb.create_sheet('纸尿裤库存结构')
    rows = []
    d = CAT['DIAPER']
    annual_volume = D(d['actual_volume'])
    for size, share, inv in DIAPER_SIZE_ROWS:
        sales = annual_volume * share / Decimal('100')
        weekly = sales / Decimal('52')
        cover = D(inv) / weekly
        rows.append((size, float(share), int(sales), inv, float(pct_value(inv, DIAPER_INV_TOTAL)), round(float(cover), 1), '高需求偏低' if size in ('L', 'XL') else '低需求偏高'))
    rows.append(('L+XL合计', float(DIAPER_LXL_DEMAND_SHARE), int(annual_volume * DIAPER_LXL_DEMAND_SHARE / Decimal('100')), sum(x[2] for x in DIAPER_SIZE_ROWS if x[0] in ('L', 'XL')), float(DIAPER_LXL_INV_SHARE), '', '结构性错配核心证据'))
    write_table(ws, '附件05-2 纸尿裤尺码库存结构快照（2025-12-31）', ['尺码', '全年销量占比%', '折算销量(件)', '期末库存(件)', '库存占比%', '库存覆盖周数', '结构判断'], rows, [12, 16, 16, 16, 14, 16, 30])

    ws = wb.create_sheet('奶粉价格战证据')
    rows = []
    milk = CAT['MILK']
    mm = MONTHLY['MILK']
    for i in range(5, 12):
        rows.append((MONTH_NAMES[i], mm['volume'][i], float(mm['asp'][i]), xr(D(mm['volume'][i]) * mm['asp'][i]), milk['monthly_target_gmv'][i], xr(D(mm['volume'][i]) * mm['asp'][i] - D(milk['monthly_target_gmv'][i])), mm['promo_depth'][i], mm['comp_index'][i], float((mm['asp'][i] / milk['target_price'] - D1) * 100), mm['events'][i]))
    write_table(ws, '附件05-3 奶粉6~12月价格战证据', ['月份', '销量(件)', '成交均价', '实际GMV', '目标GMV', 'GMV差异', '促销深度%', '竞品价格指数', '较目标均价%', '事件'], rows, [10, 13, 12, 16, 16, 16, 12, 14, 14, 14])

    ws = wb.create_sheet('玩具清仓证据')
    rows = []
    toy = CAT['TOY']
    tm = MONTHLY['TOY']
    for i in range(8, 12):
        rows.append((MONTH_NAMES[i], tm['volume'][i], float(tm['asp'][i]), xr(D(tm['volume'][i]) * tm['asp'][i]), tm['promo_depth'][i], tm['comp_index'][i], toy['ending_inventory'], float(toy['sellthrough_pct']), float(toy['refund_rate_pct']), tm['events'][i]))
    write_table(ws, '附件05-4 玩具9~12月清仓效率证据', ['月份', '销量(件)', '成交均价', '实际GMV', '促销深度%', '竞品价格指数', '期末库存(件)', '年度售罄率%', '年度退款率%', '事件'], rows, [10, 13, 12, 16, 12, 14, 15, 14, 14, 14])

    ws = wb.create_sheet('证据使用边界')
    rows = [
        ('事实', '附件中的销量、GMV、价格、缺货率、库存和事件记录可直接引用。'),
        ('计算', '缺货损失、量价贡献、库存覆盖周数必须按附件03公式复算。'),
        ('推断', '竞品促销对需求的影响、包装切换对销量的影响属于经营推断，需标注证据边界。'),
        ('禁止', '不得把全部销量缺口都归因于缺货；不得把奶粉销量增长解释为价盘健康；不得把玩具GMV基本达标等同于清仓成功。'),
    ]
    write_table(ws, '附件05-5 证据使用边界', ['类型', '要求'], rows, [14, 116])
    save_wb(wb, os.path.join(ATT, '附件05_品类事件与异常归因证据.xlsx'))


# ============ 交付物 ============
def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '复盘总览'
    rows = [
        ('分析窗口', '2025-01-01~2025-12-31'),
        ('复盘基准日', '2026-01-15'),
        ('复盘口径', '全年口径、品类维度、量价拆解为主；不是单场大促漏斗复盘'),
        ('GMV目标/实际/差异', f"{money0(TOTAL['target_gmv'])} / {money0(TOTAL['actual_gmv'])} / {money0(TOTAL['diff_gmv'])} 元"),
        ('GMV差异率', pct1(TOTAL['diff_rate_pct'])),
        ('毛利目标/实际/差异', f"{money2(TOTAL['target_gp'])} / {money2(TOTAL['actual_gp'])} / {money2(TOTAL['gp_diff'])} 元"),
        ('毛利差异率', pct1(TOTAL['gp_diff_rate_pct'])),
        ('结构判断', f"负向缺口{money0(TOTAL['negative_gap_total'])}元，正向对冲{money0(TOTAL['positive_offset_total'])}元"),
        ('核心结论', '纸尿裤销量缺口、奶粉价盘失守、玩具低效清仓共同侵蚀利润；辅食和出行装备形成正向对冲'),
    ]
    write_table(ws, '2025年度品类经营目标差异复盘报告｜复盘总览', ['字段', '内容'], rows, [24, 116])

    ws = wb.create_sheet('目标与季节勾稽')
    rows = []
    for c in CATS:
        rows.append((c['name'], c['role'], xr(c['base_gmv']), float(c['target_growth_pct']), c['target_volume'], xr(c['target_price']), xr(c['target_gmv']), sum(c['monthly_target_gmv']), xr(D(sum(c['monthly_target_gmv'])) - c['target_gmv']), '通过'))
    write_table(ws, '年度目标依据与月度季节勾稽', ['品类', '角色', '2024基数GMV', '目标增长率%', '目标销量', '目标均价', '年度目标GMV', '月度目标合计', '差额', '结论'], rows, [14, 10, 16, 14, 14, 12, 16, 16, 10, 10])

    ws = wb.create_sheet('量价拆解')
    rows = []
    for c in CATS:
        rows.append((c['name'], xr(c['target_gmv']), xr(c['actual_gmv']), xr(c['diff_gmv']), float(c['diff_rate_pct']), c['target_volume'], c['actual_volume'], c['volume_diff'], float(c['target_price']), float(c['actual_asp']), xr(c['volume_contrib']), xr(c['price_contrib']), xr(c['volume_contrib'] + c['price_contrib'] - c['diff_gmv']), float(c['volume_share_pct']), float(c['price_share_pct']), c['dominant'], '是' if c['hedge'] else '否', c['grade']))
    write_table(ws, '品类×量价拆解与达标分级', ['品类', '目标GMV', '实际GMV', '差异额', '差异率%', '目标销量', '实际销量', '销量差', '目标均价', '实际均价', '量贡献', '价贡献', '闭合差额', '量占比%', '价占比%', '主因', '对冲', '分级'], rows, [13] + [15] * 17)

    ws = wb.create_sheet('漏斗双口径')
    rows = []
    for c in CATS:
        rows.append((c['name'], c['target_uv'], c['target_orders'], float(c['target_cvr_pct']), float(c['target_aov']), xr(c['target_gmv']), c['actual_uv'], c['actual_orders'], float(c['actual_cvr_pct']), float(c['actual_aov']), xr(c['actual_gmv']), 0))
    rows.append(('合计', TOTAL['target_uv'], TOTAL['target_orders'], float(TOTAL['target_cvr_pct']), float(TOTAL['target_aov']), xr(TOTAL['target_gmv']), TOTAL['actual_uv'], TOTAL['actual_orders'], float(TOTAL['actual_cvr_pct']), float(TOTAL['actual_aov']), xr(TOTAL['actual_gmv']), 0))
    write_table(ws, 'GMV=UV×CVR×AOV双口径核验', ['品类', '目标UV', '目标订单', '目标CVR%', '目标AOV', '目标GMV', '实际UV', '实际订单', '实际CVR%', '实际AOV', '实际GMV', '链式差额'], rows, [13, 14, 12, 12, 12, 16, 14, 12, 12, 12, 16, 12])

    ws = wb.create_sheet('异常深挖')
    d = CAT['DIAPER']
    milk = CAT['MILK']
    toy = CAT['TOY']
    rows = [
        ('纸尿裤', 'Q4缺口集中', f"Q4目标{money0(d['q4_target'])}元、实际{money0(d['q4_actual'])}元、缺口{money0(d['q4_gap'])}元，占全年缺口{pct1(d['q4_gap_share_pct'])}", '附件04月度明细'),
        ('纸尿裤', '缺货损失', f"全年缺货损失{num0(d['stockout_loss_units'])}件，占销量缺口{pct1(d['stockout_gap_share_pct'])}；按目标均价折算{money0(d['stockout_loss_gmv'])}元", '附件04缺货率+VP-008'),
        ('纸尿裤', '库存结构', 'L/XL销量占比56.0%、库存占比25.6%；L覆盖3.0周、XL覆盖4.6周，S/XXL分别为18/19周', '附件05库存结构'),
        ('奶粉', '价盘失守', f"实际均价{money2(milk['actual_asp'])}元，较240元下降{pct1(abs(milk['asp_diff_rate_pct']))}；价贡献{money0(milk['price_contrib'])}元", '附件02+VP-004'),
        ('奶粉', '时间结构', f"H1差异{money0(milk['h1_diff'])}元，H2差异{money0(milk['h2_diff'])}元；11月竞品价格指数92", '附件04/附件05'),
        ('奶粉', '毛利侵蚀', f"毛利率28.0%→22.4%，毛利差异{money2(milk['gp_diff'])}元", '附件02'),
        ('玩具', '清仓低效', f"GMV差异{money0(toy['diff_gmv'])}元但售罄率{pct1(toy['sellthrough_pct'])}、退款率{pct1(toy['refund_rate_pct'])}；价贡献{money0(toy['price_contrib'])}元", '附件02/附件05'),
    ]
    write_table(ws, '异常品类深挖归因', ['品类', '主题', '证据链结论', '来源'], rows, [14, 18, 108, 30])

    ws = wb.create_sheet('健康指标')
    rows = []
    for c in CATS:
        rows.append((c['name'], float(c['refund_rate_pct']), float(c['refund_cap']), '超限' if c['refund_over'] else '达标', float(c['actual_margin'] * 100), float(c['target_margin'] * 100), float(c['margin_pp']), float(c['sellthrough_pct']), float(c['target_sellthrough']), '预警' if c['sellthrough_pct'] < c['target_sellthrough'] else '达标'))
    write_table(ws, '退款率、毛利率、售罄率健康核验', ['品类', '退款率%', '上限%', '退款判定', '实际毛利率%', '目标毛利率%', '毛利率差pct', '售罄率%', '目标售罄率%', '库存判定'], rows, [14, 12, 10, 12, 14, 14, 14, 12, 14, 12])

    ws = wb.create_sheet('行动与目标修订')
    action_rows = []
    for row in TABLES['ACTION_TABLE'].splitlines()[2:]:
        cells = row.strip('|').split('|')
        action_rows.append(tuple(cells))
    write_table(ws, '行动建议与2026目标修订启示', ['品类', '角色', '行动', '责任', '验证周期', '量化闸门', '2026目标修订启示'], action_rows, [12, 10, 70, 28, 18, 48, 42])

    ws = wb.create_sheet('口径核验')
    audit_rows = []
    for row in TABLES['AUDIT_TABLE'].splitlines()[2:]:
        audit_rows.append(tuple(row.strip('|').split('|')))
    write_table(ws, '口径核验与审计轨迹', ['校验项', '结果', '证据/差额'], audit_rows, [34, 26, 80])
    save_wb(wb, os.path.join(DEL, '2025年度品类经营目标差异复盘报告.xlsx'))


# ============ stats 与 spec 渲染 ============
def build_tokens():
    d = CAT['DIAPER']
    milk = CAT['MILK']
    toy = CAT['TOY']
    tokens = dict(TABLES)
    tokens.update({
        'TOTAL_TARGET_GMV': money0(TOTAL['target_gmv']),
        'TOTAL_ACTUAL_GMV': money0(TOTAL['actual_gmv']),
        'TOTAL_DIFF_GMV': money0(TOTAL['diff_gmv']),
        'TOTAL_DIFF_RATE_PCT': pct1(TOTAL['diff_rate_pct']),
        'TOTAL_TARGET_VOLUME': num0(TOTAL['target_volume']),
        'TOTAL_ACTUAL_VOLUME': num0(TOTAL['actual_volume']),
        'TOTAL_VOLUME_DIFF_RATE_PCT': pct1(TOTAL['volume_diff_rate_pct']),
        'TOTAL_TARGET_UV': num0(TOTAL['target_uv']),
        'TOTAL_ACTUAL_UV': num0(TOTAL['actual_uv']),
        'TOTAL_UV_DIFF_RATE_PCT': pct1(TOTAL['uv_diff_rate_pct']),
        'TOTAL_TARGET_ORDERS': num0(TOTAL['target_orders']),
        'TOTAL_ACTUAL_ORDERS': num0(TOTAL['actual_orders']),
        'TOTAL_ORDER_DIFF_RATE_PCT': pct1(TOTAL['order_diff_rate_pct']),
        'TOTAL_TARGET_CVR_PCT': pct2(TOTAL['target_cvr_pct']),
        'TOTAL_ACTUAL_CVR_PCT': pct2(TOTAL['actual_cvr_pct']),
        'TOTAL_TARGET_AOV': money2(TOTAL['target_aov']),
        'TOTAL_ACTUAL_AOV': money2(TOTAL['actual_aov']),
        'TOTAL_AOV_DIFF_RATE_PCT': pct1(TOTAL['aov_diff_rate_pct']),
        'TOTAL_TARGET_GP': money2(TOTAL['target_gp']),
        'TOTAL_ACTUAL_GP': money2(TOTAL['actual_gp']),
        'TOTAL_GP_DIFF': money2(TOTAL['gp_diff']),
        'TOTAL_GP_DIFF_RATE_PCT': pct1(TOTAL['gp_diff_rate_pct']),
        'NEGATIVE_GAP_TOTAL': money0(TOTAL['negative_gap_total']),
        'POSITIVE_OFFSET_TOTAL': money0(TOTAL['positive_offset_total']),
        'REFUND_OVER_COUNT': str(sum(1 for c in CATS if c['refund_over'])),
        'SELLTHROUGH_WARN_COUNT': str(sum(1 for c in CATS if c['sellthrough_pct'] < c['target_sellthrough'])),
        'MARGIN_WARN_COUNT': str(sum(1 for c in CATS if c['margin_pp'] < 0)),
    })
    for c in CATS:
        p = c['key']
        tokens.update({
            f'{p}_TARGET_GMV': money0(c['target_gmv']),
            f'{p}_ACTUAL_GMV': money0(c['actual_gmv']),
            f'{p}_DIFF_GMV': money0(c['diff_gmv']),
            f'{p}_DIFF_RATE_PCT': pct1(c['diff_rate_pct']),
            f'{p}_TARGET_VOLUME': num0(c['target_volume']),
            f'{p}_ACTUAL_VOLUME': num0(c['actual_volume']),
            f'{p}_VOLUME_DIFF': num0(c['volume_diff']),
            f'{p}_VOLUME_DIFF_ABS': num0(abs(D(c['volume_diff']))),
            f'{p}_VOLUME_DIFF_RATE_PCT': pct1(c['volume_diff_rate_pct']),
            f'{p}_TARGET_PRICE': money0(c['target_price']),
            f'{p}_ASP_DIFF': money2(c['asp_diff']),
            f'{p}_ASP_DIFF_RATE_ABS_PCT': pct1(abs(c['asp_diff_rate_pct'])),
            f'{p}_VOLUME_CONTRIB': money0(c['volume_contrib']),
            f'{p}_PRICE_CONTRIB': money0(c['price_contrib']),
            f'{p}_VOLUME_SHARE_PCT': pct1(c['volume_share_pct']),
            f'{p}_PRICE_SHARE_PCT': pct1(c['price_share_pct']),
            f'{p}_ACTUAL_ASP': money2(c['actual_asp']),
            f'{p}_REFUND_RATE_PCT': pct1(c['refund_rate_pct']),
            f'{p}_REFUND_CAP_PCT': pct1(c['refund_cap']),
            f'{p}_TARGET_MARGIN_PCT': pct1(c['target_margin'] * 100),
            f'{p}_ACTUAL_MARGIN_PCT': pct1(c['actual_margin'] * 100),
            f'{p}_MARGIN_DIFF_PP': pp1(c['margin_pp']),
            f'{p}_MARGIN_DIFF_ABS_PP': pp1(abs(c['margin_pp'])),
            f'{p}_SELLTHROUGH_PCT': pct1(c['sellthrough_pct']),
            f'{p}_TARGET_SELLTHROUGH_PCT': pct1(c['target_sellthrough']),
            f'{p}_ENDING_INVENTORY': num0(c['ending_inventory']),
        })
    size_cover = {}
    for size, share, inv in DIAPER_SIZE_ROWS:
        size_sales = D(d['actual_volume']) * share / Decimal('100')
        size_cover[size] = D(inv) / (size_sales / Decimal('52'))
    tokens.update({
        'DIAPER_Q4_TARGET_GMV': money0(d['q4_target']),
        'DIAPER_Q4_ACTUAL_GMV': money0(d['q4_actual']),
        'DIAPER_Q4_GAP_GMV': money0(d['q4_gap']),
        'DIAPER_Q4_GAP_SHARE_PCT': pct1(d['q4_gap_share_pct']),
        'DIAPER_OCT_GAP_GMV': money0(d['oct_gap']),
        'DIAPER_NOV_GAP_GMV': money0(d['nov_gap']),
        'DIAPER_DEC_GAP_GMV': money0(d['dec_gap']),
        'DIAPER_NOV_STOCKOUT_RATE_PCT': pct1(MONTHLY['DIAPER']['stockout'][10] * 100),
        'DIAPER_NOV_STOCKOUT_LOSS_UNITS': num0(d['stockout_losses'][10]),
        'DIAPER_STOCKOUT_LOSS_UNITS': num0(d['stockout_loss_units']),
        'DIAPER_STOCKOUT_LOSS_GMV': money0(d['stockout_loss_gmv']),
        'DIAPER_STOCKOUT_GAP_SHARE_PCT': pct1(d['stockout_gap_share_pct']),
        'DIAPER_REMAINING_GAP_UNITS': num0(d['remaining_gap_units']),
        'DIAPER_LXL_DEMAND_SHARE_PCT': pct1(DIAPER_LXL_DEMAND_SHARE),
        'DIAPER_LXL_INV_SHARE_PCT': pct1(DIAPER_LXL_INV_SHARE),
        'DIAPER_L_COVER_WEEKS': str(size_cover['L'].quantize(Decimal('0.1'), rounding=ROUND_HALF_UP)),
        'DIAPER_XL_COVER_WEEKS': str(size_cover['XL'].quantize(Decimal('0.1'), rounding=ROUND_HALF_UP)),
        'DIAPER_S_COVER_WEEKS': str(size_cover['S'].quantize(Decimal('0.1'), rounding=ROUND_HALF_UP)),
        'DIAPER_XXL_COVER_WEEKS': str(size_cover['XXL'].quantize(Decimal('0.1'), rounding=ROUND_HALF_UP)),
        'MILK_ASP_DROP_PCT': pct1(abs(milk['asp_diff_rate_pct'])),
        'MILK_H1_DIFF_GMV': money0(milk['h1_diff']),
        'MILK_H2_DIFF_GMV': money0(milk['h2_diff']),
        'MILK_Q4_GAP_GMV': money0(milk['q4_gap']),
        'MILK_JAN_ASP': money0(MONTHLY['MILK']['asp'][0]),
        'MILK_NOV_ASP': money0(MONTHLY['MILK']['asp'][10]),
        'MILK_NOV_COMP_INDEX': str(MONTHLY['MILK']['comp_index'][10]),
        'MILK_NOV_VS_JAN_DROP_PCT': pct1(abs(milk['nov_vs_jan_drop_pct'])),
        'MILK_GP_DIFF': money2(milk['gp_diff']),
        'TOY_SEP_ASP': money0(MONTHLY['TOY']['asp'][8]),
        'TOY_NOV_ASP': money0(MONTHLY['TOY']['asp'][10]),
        'TOY_SEP_NOV_ASP_DROP_PCT': pct1(abs(toy['sep_nov_asp_drop_pct'])),
    })
    return tokens


def render_value(value, tokens):
    if isinstance(value, str):
        out = value
        for k, v in tokens.items():
            out = out.replace('{{' + k + '}}', str(v))
        return out
    if isinstance(value, list):
        return [render_value(x, tokens) for x in value]
    return value


def render_spec():
    path = os.path.join(HERE, 'spec.json')
    with open(path, encoding='utf-8') as f:
        spec = json.load(f)
    keys = ['prompt', 'steps', 'golden', 'rubrics']
    if 'text_templates' not in spec:
        spec['text_templates'] = {k: spec[k] for k in keys}
    templates = spec['text_templates']
    tokens = build_tokens()
    for k in keys:
        spec[k] = render_value(templates[k], tokens)
    rendered = json.dumps({k: spec[k] for k in keys}, ensure_ascii=False)
    if '{{' in rendered or '}}' in rendered:
        unresolved = sorted(set(part.split('}}')[0] for part in rendered.split('{{')[1:]))
        raise RuntimeError('unresolved spec tokens: ' + ','.join(unresolved))
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(spec, f, ensure_ascii=False, indent=1)
    print('write spec.json rendered', os.path.getsize(path))


def jnum(x):
    x = D(x)
    if x == x.to_integral_value():
        return int(x)
    return float(x)


def write_stats():
    category_stats = {}
    for c in CATS:
        category_stats[c['key']] = {
            'name': c['name'], 'role': c['role'],
            'target_gmv': jnum(c['target_gmv']), 'actual_gmv': jnum(c['actual_gmv']),
            'diff_gmv': jnum(c['diff_gmv']), 'diff_rate_pct': float(c['diff_rate_pct']),
            'target_volume': c['target_volume'], 'actual_volume': c['actual_volume'],
            'volume_diff': c['volume_diff'], 'target_price': jnum(c['target_price']), 'actual_asp': float(c['actual_asp']),
            'volume_contrib': jnum(c['volume_contrib']), 'price_contrib': jnum(c['price_contrib']),
            'decomposition_check': jnum(c['volume_contrib'] + c['price_contrib'] - c['diff_gmv']),
            'volume_share_pct': float(c['volume_share_pct']), 'price_share_pct': float(c['price_share_pct']),
            'grade': c['grade'], 'refund_rate_pct': float(c['refund_rate_pct']), 'refund_cap_pct': float(c['refund_cap']),
            'actual_margin_pct': float(c['actual_margin'] * 100), 'target_margin_pct': float(c['target_margin'] * 100),
            'gp_diff': jnum(c['gp_diff']), 'sellthrough_pct': float(c['sellthrough_pct']), 'target_sellthrough_pct': float(c['target_sellthrough']),
            'monthly_target_sum': sum(c['monthly_target_gmv']), 'monthly_actual_sum': jnum(sum(c['monthly_gmv'], D0)),
            'stockout_loss_units': c['stockout_loss_units'],
        }
    d = CAT['DIAPER']
    milk = CAT['MILK']
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby 2025年度品类经营目标差异复盘；全年口径、品类×量价拆解、异常品类深挖',
        'differentiation': '与618单场大促漏斗归因不同，本题使用2025全年口径和品类×量价拆解，并只用UV×CVR×AOV作交叉验证',
        'meta': {'meta_hit': True, 'ability_options_source': '参考包ability文本5个条目，pick全选合成[5/5]', 'ability_pick': [0, 1, 2, 3, 4]},
        'total': {k: (float(v) if isinstance(v, Decimal) and v != v.to_integral_value() else jnum(v) if isinstance(v, Decimal) else v) for k, v in TOTAL.items()},
        'categories': category_stats,
        'deep_dive': {
            'diaper': {
                'q4_target_gmv': jnum(d['q4_target']), 'q4_actual_gmv': jnum(d['q4_actual']), 'q4_gap_gmv': jnum(d['q4_gap']),
                'q4_gap_share_pct': float(d['q4_gap_share_pct']), 'stockout_loss_units': d['stockout_loss_units'],
                'stockout_loss_gmv_at_target_price': jnum(d['stockout_loss_gmv']), 'stockout_gap_share_pct': float(d['stockout_gap_share_pct']),
                'remaining_gap_units': d['remaining_gap_units'], 'lx_demand_share_pct': float(DIAPER_LXL_DEMAND_SHARE), 'lx_inventory_share_pct': float(DIAPER_LXL_INV_SHARE),
                'equation_stockout': f"sum(actual_volume/(1-stockout_rate)-actual_volume)={num0(d['stockout_loss_units'])}件",
            },
            'milk': {
                'h1_diff_gmv': jnum(milk['h1_diff']), 'h2_diff_gmv': jnum(milk['h2_diff']), 'q4_gap_gmv': jnum(milk['q4_gap']),
                'actual_asp': float(milk['actual_asp']), 'asp_drop_pct': float(abs(milk['asp_diff_rate_pct'])),
                'nov_vs_jan_drop_pct': float(abs(milk['nov_vs_jan_drop_pct'])), 'gp_diff': jnum(milk['gp_diff']),
                'price_contrib': jnum(milk['price_contrib']), 'volume_contrib': jnum(milk['volume_contrib']),
            },
        },
        'self_consistency': {
            'target_decomposition': f"Σ品类目标GMV={money0(TOTAL['target_gmv'])}；每品类目标GMV=目标销量×目标均价",
            'actual_decomposition': f"Σ月度GMV=年度实际GMV；Σ品类实际GMV={money0(TOTAL['actual_gmv'])}",
            'volume_price': f"量贡献+价贡献=GMV差异，{len(CATS)}品类差额均为0元",
            'funnel': 'GMV=UV×(订单/UV)×(GMV/订单)，目标与实际合计差额均为0元',
            'structural_offset': f"负向缺口{money0(TOTAL['negative_gap_total'])}元+正向对冲{money0(TOTAL['positive_offset_total'])}元=总差异{money0(TOTAL['diff_gmv'])}元",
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
    write_stats()
    render_spec()
    print('DONE', TID, 'actual_gmv', money0(TOTAL['actual_gmv']), 'diff', money0(TOTAL['diff_gmv']))


if __name__ == '__main__':
    main()
