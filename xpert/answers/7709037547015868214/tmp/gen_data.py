#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037547015868214 制定店铺活动日历（P1 meta_hit=true）
# 场景：棉朵BloomBaby 2026Q3 滚动活动日历；会员日/品类日/清仓节奏+库存水位联动。
import json
import os
import sys
from collections import defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, getcontext

import openpyxl

getcontext().prec = 28

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037547015868214'
CENT = Decimal('0.01')
D0 = Decimal('0')
QSTART = date(2026, 7, 1)
QEND = date(2026, 9, 30)
BUDGET_CAP = Decimal('400000')
TARGET_GMV = Decimal('50200000')
TARGET_MONTHLY = {
    '2026-07': Decimal('17300000'),
    '2026-08': Decimal('16950000'),
    '2026-09': Decimal('15950000'),
}
TARGET_YOY_BASE = Decimal('45900000')
TARGET_YOY_MONTHLY_BASE = {
    '2026-07': Decimal('15600000'),
    '2026-08': Decimal('15400000'),
    '2026-09': Decimal('14900000'),
}
FREEZE_START = date(2026, 9, 5)
FREEZE_END = date(2026, 9, 14)


def D(x):
    return Decimal(str(x))


def q2(x):
    return D(x).quantize(CENT)


def f2(x):
    return float(q2(x))


def f4(x):
    return float(D(x).quantize(Decimal('0.0001')))


def money(x):
    return f'{q2(x):,.2f}'


def pct1(x):
    return float(D(x * 100).quantize(Decimal('0.1')))


def dparse(s):
    return datetime.strptime(s, '%Y-%m-%d').date()


def dstr(d):
    return d.isoformat()


def iter_days(s, e):
    d = s
    while d <= e:
        yield d
        d += timedelta(days=1)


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


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


# ============ 经营周、品类、渠道 ============
WEEKS = []
for i in range(12):
    s = QSTART + timedelta(days=7 * i)
    WEEKS.append({'week': f'W{i + 1:02d}', 'start': s, 'end': s + timedelta(days=6), 'days': 7})
WEEKS.append({'week': 'W13', 'start': QSTART + timedelta(days=84), 'end': QEND, 'days': 8})
assert sum(w['days'] for w in WEEKS) == 92


def week_index(d):
    for i, w in enumerate(WEEKS):
        if w['start'] <= d <= w['end']:
            return i
    raise ValueError(d)


CATEGORIES = ['纸尿裤', '奶粉', '辅食', '洗护', '玩具', '出行装备']
CAT_DATA = {
    '纸尿裤': {'base_units': 13500, 'asp': Decimal('109'), 'role': '引流/高频复购', 'index': [1.00, 1.03, 1.02, 1.01, 0.99, 1.00, 1.02, 1.03, 1.04, 1.05, 1.05, 1.06, 1.08]},
    '奶粉': {'base_units': 3200, 'asp': Decimal('238'), 'role': '利润/供给约束', 'index': [0.98, 1.00, 1.01, 1.00, 1.02, 1.04, 1.03, 1.02, 1.01, 1.03, 1.05, 1.06, 1.08]},
    '辅食': {'base_units': 7600, 'asp': Decimal('69'), 'role': '利润/成长', 'index': [1.02, 1.01, 1.00, 1.00, 1.01, 1.03, 1.05, 1.06, 1.08, 1.09, 1.10, 1.11, 1.12]},
    '洗护': {'base_units': 5200, 'asp': Decimal('59'), 'role': '形象/毛利补充', 'index': [1.08, 1.07, 1.04, 1.00, 0.97, 0.95, 0.93, 0.91, 0.90, 0.89, 0.88, 0.87, 0.86]},
    '玩具': {'base_units': 2000, 'asp': Decimal('129'), 'role': '清仓/益智内容', 'index': [0.92, 0.90, 0.88, 0.86, 0.84, 0.84, 0.86, 0.90, 0.95, 1.00, 1.05, 1.10, 1.15]},
    '出行装备': {'base_units': 980, 'asp': Decimal('459'), 'role': '季节/季末清仓', 'index': [1.15, 1.12, 1.08, 1.02, 0.96, 0.90, 0.84, 0.78, 0.72, 0.66, 0.60, 0.55, 0.50]},
}
CHANNELS = ['天猫旗舰店', '京东自营', '抖音旗舰店', '微信小程序']
CHANNEL_SHARE = {
    '纸尿裤': {'天猫旗舰店': Decimal('0.40'), '京东自营': Decimal('0.30'), '抖音旗舰店': Decimal('0.20'), '微信小程序': Decimal('0.10')},
    '奶粉': {'天猫旗舰店': Decimal('0.35'), '京东自营': Decimal('0.35'), '抖音旗舰店': Decimal('0.15'), '微信小程序': Decimal('0.15')},
    '辅食': {'天猫旗舰店': Decimal('0.38'), '京东自营': Decimal('0.27'), '抖音旗舰店': Decimal('0.25'), '微信小程序': Decimal('0.10')},
    '洗护': {'天猫旗舰店': Decimal('0.36'), '京东自营': Decimal('0.24'), '抖音旗舰店': Decimal('0.25'), '微信小程序': Decimal('0.15')},
    '玩具': {'天猫旗舰店': Decimal('0.34'), '京东自营': Decimal('0.22'), '抖音旗舰店': Decimal('0.32'), '微信小程序': Decimal('0.12')},
    '出行装备': {'天猫旗舰店': Decimal('0.30'), '京东自营': Decimal('0.30'), '抖音旗舰店': Decimal('0.20'), '微信小程序': Decimal('0.20')},
}
for c in CATEGORIES:
    assert sum(CHANNEL_SHARE[c].values()) == Decimal('1.00')

WEEK_UNITS = {}
for cat in CATEGORIES:
    WEEK_UNITS[cat] = [round(CAT_DATA[cat]['base_units'] * x) for x in CAT_DATA[cat]['index']]

DAILY = {}
d = QSTART
while d <= QEND:
    wi = week_index(d)
    DAILY[d] = {}
    for cat in CATEGORIES:
        units = D(WEEK_UNITS[cat][wi]) / D(WEEKS[wi]['days'])
        DAILY[d][cat] = {'units': units, 'gmv': units * CAT_DATA[cat]['asp']}
    d += timedelta(days=1)

BASELINE_CATEGORY_UNITS = {c: sum(WEEK_UNITS[c]) for c in CATEGORIES}
BASELINE_CATEGORY_GMV = {c: sum(D(WEEK_UNITS[c][i]) * CAT_DATA[c]['asp'] for i in range(13)) for c in CATEGORIES}
BASELINE_GMV = sum(BASELINE_CATEGORY_GMV.values(), D0)
MONTHLY_BASELINE = defaultdict(lambda: D0)
MONTHLY_UNITS = defaultdict(lambda: D0)
for day, cats in DAILY.items():
    m = day.strftime('%Y-%m')
    for cat in CATEGORIES:
        MONTHLY_BASELINE[m] += cats[cat]['gmv']
        MONTHLY_UNITS[m] += cats[cat]['units']

# ============ 库存 ============
INITIAL_STOCK = {
    '纸尿裤': Decimal('69000'),
    '奶粉': Decimal('8800'),
    '辅食': Decimal('33500'),
    '洗护': Decimal('36500'),
    '玩具': Decimal('29000'),
    '出行装备': Decimal('12800'),
}
INBOUND_RATIO = {
    '纸尿裤': [Decimal('0.95')] * 13,
    '奶粉': [Decimal('0.68')] * 5 + [Decimal('1.05')] * 8,
    '辅食': [Decimal('0.95')] * 13,
    '洗护': [Decimal('0.65')] * 13,
    '玩具': [Decimal('0.10')] * 13,
    '出行装备': [Decimal('0.04')] * 13,
}
INBOUND_UNITS = {(c, i): round(D(WEEK_UNITS[c][i]) * INBOUND_RATIO[c][i]) for c in CATEGORIES for i in range(13)}
INVENTORY_RULES = {
    '纸尿裤': {'category_min_cover': Decimal('2.0'), 'member_min_cover': Decimal('1.8'), 'post_safety_cover': Decimal('1.2'), 'clearance_trigger_cover': Decimal('6.0'), 'clearance_allowed': False, 'target_max_cover': Decimal('6.0')},
    '奶粉': {'category_min_cover': Decimal('2.5'), 'member_min_cover': Decimal('1.8'), 'post_safety_cover': Decimal('1.2'), 'clearance_trigger_cover': Decimal('999.0'), 'clearance_allowed': False, 'target_max_cover': Decimal('4.5')},
    '辅食': {'category_min_cover': Decimal('2.0'), 'member_min_cover': Decimal('1.8'), 'post_safety_cover': Decimal('1.2'), 'clearance_trigger_cover': Decimal('6.0'), 'clearance_allowed': True, 'target_max_cover': Decimal('5.5')},
    '洗护': {'category_min_cover': Decimal('2.0'), 'member_min_cover': Decimal('1.8'), 'post_safety_cover': Decimal('1.2'), 'clearance_trigger_cover': Decimal('6.0'), 'clearance_allowed': True, 'target_max_cover': Decimal('5.5')},
    '玩具': {'category_min_cover': Decimal('2.0'), 'member_min_cover': Decimal('1.8'), 'post_safety_cover': Decimal('1.0'), 'clearance_trigger_cover': Decimal('6.0'), 'clearance_allowed': True, 'target_max_cover': Decimal('5.0')},
    '出行装备': {'category_min_cover': Decimal('2.0'), 'member_min_cover': Decimal('1.8'), 'post_safety_cover': Decimal('1.0'), 'clearance_trigger_cover': Decimal('6.0'), 'clearance_allowed': True, 'target_max_cover': Decimal('4.5')},
}
for _rule in INVENTORY_RULES.values():
    _rule['member_post_cover'] = Decimal('1.0')

# ============ 活动 ============
def ev(eid, name, typ, s, e, cats, unit_uplift, price_factor, rate, fixed_cost, priority, channels=None, fixed=False, note=''):
    return {
        'id': eid, 'name': name, 'type': typ, 'start': dparse(s), 'end': dparse(e),
        'cats': list(cats), 'scope': list(cats), 'unit_uplift': unit_uplift,
        'price_factor': price_factor, 'rate': D(rate), 'fixed_cost': D(fixed_cost),
        'priority': priority, 'channels': list(channels or CHANNELS), 'fixed': fixed,
        'note': note, 'status': '待评估', 'reasons': [], 'inventory': {},
    }


MEMBER_UPLIFT = {'纸尿裤': Decimal('0.22'), '奶粉': Decimal('0.08'), '辅食': Decimal('0.18'), '洗护': Decimal('0.20'), '玩具': Decimal('0.15'), '出行装备': Decimal('0.12')}
PF99_UPLIFT = {'纸尿裤': Decimal('0.28'), '奶粉': Decimal('0.16'), '辅食': Decimal('0.30'), '洗护': Decimal('0.24'), '玩具': Decimal('0.32'), '出行装备': Decimal('0.20')}
FIXED_EVENTS = [
    ev('MB-07', '7月棉朵会员日', '会员日', '2026-07-17', '2026-07-19', CATEGORIES, MEMBER_UPLIFT, Decimal('0.95'), '0.018', 25000, 100, fixed=True, note='每月18日前后固定会员节奏'),
    ev('MB-08', '8月棉朵会员日', '会员日', '2026-08-18', '2026-08-20', CATEGORIES, MEMBER_UPLIFT, Decimal('0.95'), '0.018', 25000, 100, fixed=True, note='每月18日前后固定会员节奏'),
    ev('PF-99', '99划算节平台锚点', '平台锚点', '2026-09-08', '2026-09-11', CATEGORIES, PF99_UPLIFT, Decimal('0.93'), '0.022', 45000, 100, fixed=True, note='平台日期不可改，前后3天冻结'),
    ev('MB-09', '9月棉朵会员日', '会员日', '2026-09-18', '2026-09-20', CATEGORIES, MEMBER_UPLIFT, Decimal('0.95'), '0.018', 25000, 100, fixed=True, note='每月18日前后固定会员节奏'),
]
CANDIDATES = [
    ev('CD-01', '纸尿裤囤货品类日', '品类日', '2026-07-08', '2026-07-10', ['纸尿裤'], Decimal('0.38'), Decimal('0.92'), '0.020', 18000, 60, note='高频引流品类'),
    ev('CD-02', '奶粉营养品类日', '品类日', '2026-07-23', '2026-07-25', ['奶粉'], Decimal('0.30'), Decimal('0.94'), '0.018', 15000, 60, channels=['天猫旗舰店', '京东自营', '微信小程序'], note='奶粉供给约束试排'),
    ev('CD-03', '辅食喂养品类日', '品类日', '2026-08-06', '2026-08-08', ['辅食'], Decimal('0.34'), Decimal('0.93'), '0.019', 15000, 60, note='成长品类'),
    ev('CD-04', '洗护安心品类日', '品类日', '2026-08-21', '2026-08-23', ['洗护'], Decimal('0.32'), Decimal('0.92'), '0.018', 12000, 60, channels=['天猫旗舰店', '抖音旗舰店', '微信小程序'], note='紧贴会员日后的冲突样例'),
    ev('CD-05', '玩具益智品类日', '品类日', '2026-09-03', '2026-09-05', ['玩具'], Decimal('0.36'), Decimal('0.90'), '0.018', 12000, 60, channels=['天猫旗舰店', '抖音旗舰店'], note='触碰99冻结带'),
    ev('CL-01', '玩具暑期清仓脉冲', '清仓', '2026-07-24', '2026-08-02', ['玩具'], Decimal('1.60'), Decimal('0.72'), '0.014', 16000, 90, note='暑期库存释放'),
    ev('CL-02', '出行装备季中清仓脉冲', '清仓', '2026-08-09', '2026-08-13', ['出行装备'], Decimal('1.80'), Decimal('0.70'), '0.014', 14000, 90, note='夏季出行库存释放'),
    ev('CL-03', '洗护换季清仓脉冲', '清仓', '2026-08-24', '2026-08-27', ['洗护'], Decimal('1.50'), Decimal('0.78'), '0.014', 12000, 90, note='未达库存触发线的对照候选'),
    ev('CL-04', '季末联合清仓脉冲', '清仓', '2026-09-24', '2026-09-30', ['玩具', '出行装备'], Decimal('1.40'), Decimal('0.74'), '0.015', 16000, 90, note='Q3关账前库存收口'),
    ev('TH-01', '七夕亲子礼遇主题场', '主题场', '2026-08-28', '2026-08-30', ['辅食', '洗护', '玩具'], Decimal('0.30'), Decimal('0.95'), '0.020', 20000, 40, channels=['天猫旗舰店', '抖音旗舰店', '微信小程序'], note='礼赠内容主题'),
    ev('TH-02', '开学季装备主题场', '主题场', '2026-09-01', '2026-09-03', ['玩具', '出行装备'], Decimal('0.30'), Decimal('0.94'), '0.018', 15000, 40, channels=['天猫旗舰店', '京东自营', '抖音旗舰店'], note='开学季需求'),
]
ALL_EVENTS = FIXED_EVENTS + CANDIDATES

# ============ 会员容量 ============
MEMBER_TIERS = [
    ('铂金会员', 9000, Decimal('0.085'), Decimal('68')),
    ('黄金会员', 25000, Decimal('0.062'), Decimal('48')),
    ('白银会员', 38000, Decimal('0.042'), Decimal('35')),
    ('普通会员', 20000, Decimal('0.025'), Decimal('25')),
]
MEMBER_MONTH_INDEX = {'2026-07': Decimal('1.00'), '2026-08': Decimal('1.02'), '2026-09': Decimal('1.04')}
MEMBER_CAPACITY = {}
for m, idx in MEMBER_MONTH_INDEX.items():
    MEMBER_CAPACITY[m] = sum(D(n) * idx * resp * spend for _, n, resp, spend in MEMBER_TIERS)


def val_for(mapping_or_scalar, cat):
    if isinstance(mapping_or_scalar, dict):
        return D(mapping_or_scalar[cat])
    return D(mapping_or_scalar)


def channel_sum(cat, channels):
    return sum(CHANNEL_SHARE[cat][ch] for ch in channels)


def event_cat_calc(event, cat):
    chsum = channel_sum(cat, event['channels'])
    base_units = D0
    base_gmv = D0
    for day in iter_days(event['start'], event['end']):
        base_units += DAILY[day][cat]['units'] * chsum
        base_gmv += DAILY[day][cat]['gmv'] * chsum
    unit_uplift = val_for(event['unit_uplift'], cat)
    price_factor = val_for(event['price_factor'], cat)
    inc_units = base_units * unit_uplift
    expected_gmv = base_gmv * (Decimal('1') + unit_uplift) * price_factor
    inc_gmv = expected_gmv - base_gmv
    return {
        'cat': cat, 'channel_share': chsum, 'base_units': base_units, 'base_gmv': base_gmv,
        'unit_uplift': unit_uplift, 'price_factor': price_factor, 'inc_units': inc_units,
        'gmv_multiplier': (Decimal('1') + unit_uplift) * price_factor,
        'expected_gmv': expected_gmv, 'inc_gmv': inc_gmv,
    }


def calc_event(event):
    parts = [event_cat_calc(event, c) for c in event['scope']]
    out = {
        'parts': parts,
        'baseline_gmv': sum((p['base_gmv'] for p in parts), D0),
        'base_units': sum((p['base_units'] for p in parts), D0),
        'inc_units': sum((p['inc_units'] for p in parts), D0),
        'expected_gmv': sum((p['expected_gmv'] for p in parts), D0),
        'inc_gmv': sum((p['inc_gmv'] for p in parts), D0),
    }
    out['budget'] = event['fixed_cost'] + out['expected_gmv'] * event['rate']
    out['efficiency'] = out['inc_gmv'] / out['budget'] if out['budget'] else D0
    return out


def avg_daily_baseline(cat, at_date):
    last = min(QEND, at_date + timedelta(days=6))
    vals = [DAILY[d][cat]['units'] for d in iter_days(at_date, last)]
    return sum(vals, D0) / D(len(vals))


def cover_weeks(stock, cat, at_date):
    return D(stock) / (avg_daily_baseline(cat, at_date) * Decimal('7'))


def incremental_unit_map(events):
    inc = defaultdict(lambda: D0)
    for event in events:
        for cat in event['scope']:
            chsum = channel_sum(cat, event['channels'])
            unit_uplift = val_for(event['unit_uplift'], cat)
            for day in iter_days(event['start'], event['end']):
                inc[(day, cat)] += DAILY[day][cat]['units'] * chsum * unit_uplift
    return inc


def incremental_gmv_map(events):
    inc = defaultdict(lambda: D0)
    for event in events:
        for cat in event['scope']:
            chsum = channel_sum(cat, event['channels'])
            unit_uplift = val_for(event['unit_uplift'], cat)
            price_factor = val_for(event['price_factor'], cat)
            gmv_uplift = (Decimal('1') + unit_uplift) * price_factor - Decimal('1')
            for day in iter_days(event['start'], event['end']):
                inc[(day, cat)] += DAILY[day][cat]['gmv'] * chsum * gmv_uplift
    return inc


def simulate_events(events):
    inc = incremental_unit_map(events)
    stock = {c: D(INITIAL_STOCK[c]) for c in CATEGORIES}
    daily_rows = []
    for day in iter_days(QSTART, QEND):
        wi = week_index(day)
        for cat in CATEGORIES:
            if day == WEEKS[wi]['start']:
                stock[cat] += D(INBOUND_UNITS[(cat, wi)])
            stock[cat] -= DAILY[day][cat]['units'] + inc[(day, cat)]
        daily_rows.append({'date': day, 'stock': dict(stock)})
    weekly_rows = []
    for wi, w in enumerate(WEEKS):
        for cat in CATEGORIES:
            start_stock = D(INITIAL_STOCK[cat]) if wi == 0 else weekly_prev[cat]
            inbound = D(INBOUND_UNITS[(cat, wi)])
            base_use = sum(DAILY[d][cat]['units'] for d in iter_days(w['start'], w['end']))
            inc_use = sum(inc[(d, cat)] for d in iter_days(w['start'], w['end']))
            end_stock = daily_rows[(w['end'] - QSTART).days]['stock'][cat]
            weekly_rows.append({
                'week': w['week'], 'start': w['start'], 'end': w['end'], 'cat': cat,
                'start_stock': start_stock, 'inbound': inbound, 'base_use': base_use,
                'activity_inc_use': inc_use, 'end_stock': end_stock,
                'end_cover': cover_weeks(end_stock, cat, w['end']) if w['end'] < QEND else cover_weeks(end_stock, cat, QEND - timedelta(days=6)),
            })
        weekly_prev = {c: daily_rows[(w['end'] - QSTART).days]['stock'][c] for c in CATEGORIES}
    return daily_rows, weekly_rows, inc


def stock_at(daily_rows, day):
    if day < QSTART:
        return {c: D(INITIAL_STOCK[c]) for c in CATEGORIES}
    return daily_rows[(day - QSTART).days]['stock']


def overlap(a, b):
    return a['start'] <= b['end'] and b['start'] <= a['end']


def gap_days(after, before):
    return (after['start'] - before['end']).days


def shares_category_channel(a, b):
    return bool(set(a['cats']) & set(b['cats']) and set(a['channels']) & set(b['channels']))


def conflict_with_fixed(candidate):
    hits = []
    for other in FIXED_EVENTS:
        if shares_category_channel(candidate, other):
            if overlap(candidate, other):
                hits.append(f'与{other["id"]}日期重叠')
            elif candidate['start'] > other['end'] and gap_days(candidate, other) < 4:
                hits.append(f'与{other["id"]}间隔{gap_days(candidate, other)}天<4天')
            elif other['start'] > candidate['end'] and gap_days(other, candidate) < 4:
                hits.append(f'与{other["id"]}间隔{gap_days(other, candidate)}天<4天')
    return hits


def touches_freeze(event):
    return event['start'] <= FREEZE_END and FREEZE_START <= event['end']


def projected_end_cover(cat, committed_events):
    rows, _, _ = simulate_events(committed_events)
    end_stock = rows[-1]['stock'][cat]
    return cover_weeks(end_stock, cat, QEND - timedelta(days=6))


# ============ 排期评估 ============
# 固定锚点也执行品类级库存门禁。低水位品类不是取消整场活动，而是从该场scope剔除。
fixed_exclusions = []
validated_fixed = []
for event in FIXED_EVENTS:
    original_scope = list(event['cats'])
    event['scope'] = []
    for cat in original_scope:
        base_rows, _, _ = simulate_events(validated_fixed)
        pre_stock = stock_at(base_rows, event['start'] - timedelta(days=1))[cat]
        test_event = dict(event)
        test_event['scope'] = [cat]
        test_rows, _, _ = simulate_events(validated_fixed + [test_event])
        post_stock = stock_at(test_rows, event['end'])[cat]
        pre_cover = cover_weeks(pre_stock, cat, event['start'])
        post_cover = cover_weeks(post_stock, cat, event['start'])
        passed = pre_cover >= INVENTORY_RULES[cat]['member_min_cover'] and post_cover >= INVENTORY_RULES[cat]['member_post_cover']
        if passed:
            event['scope'].append(cat)
        else:
            fixed_exclusions.append({
                'event': event['id'], 'cat': cat, 'pre_cover': pre_cover, 'post_cover_if_joined': post_cover,
                'required_pre': INVENTORY_RULES[cat]['member_min_cover'], 'required_post': INVENTORY_RULES[cat]['member_post_cover'],
                'reason': '固定锚点品类级库存门禁未达，剔除该品类而非取消整场',
            })
    if not event['scope']:
        raise AssertionError(f'{event["id"]}固定锚点无可执行品类')
    event['status'] = '入选（固定锚点）'
    validated_fixed.append(event)

# 固定锚点先进入承诺日历。候选库存门禁用固定锚点+已触发清仓的承诺量评估，避免未入选主题场反向抬高库存。
committed = list(FIXED_EVENTS)
hard_pass = []
rejected = []
clearance_accepted = []

for cand in sorted(CANDIDATES, key=lambda x: (x['start'], -x['priority'], x['id'])):
    cand['reasons'] = []
    # 价格合规
    pf_values = [val_for(cand['price_factor'], c) for c in cand['cats']]
    min_pf = min(pf_values)
    if cand['type'] in {'品类日', '主题场'} and min_pf < Decimal('0.88'):
        cand['reasons'].append(f'价格系数{min_pf}<0.88，非清仓活动折扣违规')
    if cand['type'] == '清仓':
        blocked = [c for c in cand['cats'] if not INVENTORY_RULES[c]['clearance_allowed']]
        if blocked:
            cand['reasons'].append('清仓禁用品类:' + '/'.join(blocked))
    # 平台冻结带与固定节奏冲突
    if cand not in FIXED_EVENTS and touches_freeze(cand):
        cand['reasons'].append(f'触碰99平台冻结带{FREEZE_START.isoformat()}~{FREEZE_END.isoformat()}')
    hits = conflict_with_fixed(cand)
    if hits:
        cand['reasons'].extend(hits)
    # 同一品类季度只排一次品类日（本题无重复正例，保留审计）
    if cand['type'] == '品类日':
        prior_same = [x for x in hard_pass if x['type'] == '品类日' and set(x['cats']) & set(cand['cats'])]
        if prior_same:
            cand['reasons'].append('同品类季度内重复品类日')
    # 清仓节奏
    if cand['type'] == '清仓':
        prior_clear = [x for x in clearance_accepted if x['type'] == '清仓']
        too_close = [x for x in prior_clear if abs((cand['start'] - x['start']).days) < 14]
        if too_close:
            cand['reasons'].append('清仓开始日间隔<14天')
    if cand['reasons']:
        cand['status'] = '未入选'
        rejected.append(cand)
        continue

    base_rows, _, _ = simulate_events(committed)
    pre_stock_rows = stock_at(base_rows, cand['start'] - timedelta(days=1))

    if cand['type'] == '清仓':
        accepted_scope = []
        scope_notes = []
        for cat in cand['cats']:
            pre_cover = cover_weeks(pre_stock_rows[cat], cat, cand['start'])
            end_cover = projected_end_cover(cat, committed)
            trigger = pre_cover >= INVENTORY_RULES[cat]['clearance_trigger_cover'] or end_cover >= Decimal('4.0')
            cand['inventory'][cat] = {'pre_cover': pre_cover, 'projected_end_cover_committed': end_cover, 'trigger': trigger}
            if trigger:
                accepted_scope.append(cat)
            else:
                scope_notes.append(f'{cat}未触发清仓线(前覆{pre_cover.quantize(Decimal("0.01"))}周/季末{end_cover.quantize(Decimal("0.01"))}周)')
        if not accepted_scope:
            cand['status'] = '未入选'
            cand['reasons'].append('无任何品类触发清仓库存线')
            rejected.append(cand)
            continue
        cand['scope'] = accepted_scope
        if scope_notes:
            cand['note'] += '；' + '；'.join(scope_notes) + '，该品类从本场scope剔除'
        cand['status'] = '入选（库存触发）'
        clearance_accepted.append(cand)
        committed.append(cand)
        hard_pass.append(cand)
        continue

    # 品类日/主题场库存门禁
    bad = []
    inventory_notes = []
    for cat in cand['cats']:
        pre_cover = cover_weeks(pre_stock_rows[cat], cat, cand['start'])
        # 单候选临时叠加，测算活动后库存
        tmp_rows, _, _ = simulate_events(committed + [cand])
        post_stock = stock_at(tmp_rows, cand['end'])[cat]
        post_cover = cover_weeks(post_stock, cat, cand['start'])
        need = INVENTORY_RULES[cat]['category_min_cover']
        safety = INVENTORY_RULES[cat]['post_safety_cover']
        ok = pre_cover >= need and post_cover >= safety
        inventory_notes.append((cat, pre_cover, post_cover, need, safety, ok))
        cand['inventory'][cat] = {'pre_cover': pre_cover, 'post_cover_if_alone': post_cover, 'required_pre': need, 'required_post': safety, 'pass': ok}
        if not ok:
            parts = []
            if pre_cover < need:
                parts.append(f'前覆{pre_cover.quantize(Decimal("0.01"))}周<{need}周')
            else:
                parts.append(f'前覆{pre_cover.quantize(Decimal("0.01"))}周达标')
            if post_cover < safety:
                parts.append(f'后覆{post_cover.quantize(Decimal("0.01"))}周<{safety}周')
            else:
                parts.append(f'后覆{post_cover.quantize(Decimal("0.01"))}周≥{safety}周')
            bad.append(cat + '：' + '，'.join(parts))
    if bad:
        cand['status'] = '未入选'
        cand['reasons'].extend(bad)
        rejected.append(cand)
        continue
    cand['status'] = '硬门槛通过'
    hard_pass.append(cand)

# 预算贪心：固定锚点+库存触发清仓优先，其余非清仓硬通过活动按效率降序。
calc_cache = {e['id']: calc_event(e) for e in ALL_EVENTS}
fixed_budget = sum((calc_cache[e['id']]['budget'] for e in FIXED_EVENTS), D0)
clearance_budget = sum((calc_cache[e['id']]['budget'] for e in clearance_accepted), D0)
remaining_budget = BUDGET_CAP - fixed_budget - clearance_budget

discretionary = [e for e in hard_pass if e['type'] != '清仓']
discretionary.sort(key=lambda e: (-calc_cache[e['id']]['efficiency'], e['start'], e['id']))
selected_discretionary = []
for cand in discretionary:
    cost = calc_cache[cand['id']]['budget']
    if cost <= remaining_budget:
        cand['status'] = '入选（预算效率）'
        selected_discretionary.append(cand)
        remaining_budget -= cost
    else:
        cand['status'] = '未入选'
        cand['reasons'].append(f'预算效率排序轮到本场时剩余额度{money(remaining_budget)}元<本场预算{money(cost)}元')
        rejected.append(cand)

accepted = FIXED_EVENTS + clearance_accepted + selected_discretionary
accepted_ids = {e['id'] for e in accepted}
for cand in CANDIDATES:
    if cand['status'] in {'待评估', '硬门槛通过'}:
        raise AssertionError((cand['id'], cand['status']))

# 固定锚点与最终日历审计
final_daily, final_weekly, final_inc = simulate_events(accepted)
final_inc_gmv = incremental_gmv_map(accepted)
MONTHLY_INC_GMV = defaultdict(lambda: D0)
for (day, cat), val in final_inc_gmv.items():
    MONTHLY_INC_GMV[day.strftime('%Y-%m')] += val
final_calc = {e['id']: calc_event(e) for e in ALL_EVENTS}

# 固定活动库存参与审计：记录每个固定活动×品类前/后覆盖。若低水位，仍在交付物中披露；本题数据设计为无剔除。
fixed_participation = []
for event in FIXED_EVENTS:
    for cat in event['scope']:
        pre_stock = stock_at(final_daily, event['start'] - timedelta(days=1))[cat]
        post_stock = stock_at(final_daily, event['end'])[cat]
        pre_cover = cover_weeks(pre_stock, cat, event['start'])
        post_cover = cover_weeks(post_stock, cat, event['start'])
        passed = pre_cover >= INVENTORY_RULES[cat]['member_min_cover'] and post_cover >= INVENTORY_RULES[cat]['member_post_cover']
        fixed_participation.append({
            'event': event['id'], 'cat': cat, 'pre_stock': pre_stock, 'pre_cover': pre_cover,
            'post_stock': post_stock, 'post_cover': post_cover, 'pass': passed,
        })

# ============ 汇总 ============
def sum_calc(events, key):
    return sum((final_calc[e['id']][key] for e in events), D0)


accepted_by_type = defaultdict(list)
for e in accepted:
    accepted_by_type[e['type']].append(e)

TOTAL_INC_GMV = sum_calc(accepted, 'inc_gmv')
TOTAL_BASE_WINDOW_GMV = sum_calc(accepted, 'baseline_gmv')
TOTAL_EXPECTED_GMV = sum_calc(accepted, 'expected_gmv')
TOTAL_BUDGET = sum_calc(accepted, 'budget')
TOTAL_INC_UNITS = sum_calc(accepted, 'inc_units')
PLANNED_GMV = BASELINE_GMV + TOTAL_INC_GMV
TARGET_ATTAIN = PLANNED_GMV / TARGET_GMV
TARGET_YOY = TARGET_GMV / TARGET_YOY_BASE - Decimal('1')
BUDGET_USE_RATE = TOTAL_BUDGET / BUDGET_CAP

assert sum(TARGET_MONTHLY.values()) == TARGET_GMV
assert sum(TARGET_YOY_MONTHLY_BASE.values()) == TARGET_YOY_BASE
assert TOTAL_BUDGET <= BUDGET_CAP
assert abs((TOTAL_EXPECTED_GMV - TOTAL_BASE_WINDOW_GMV) - TOTAL_INC_GMV) < Decimal('0.01')

# 月度流量漏斗：订单数为整数，UV为整数，转化率与客单价倒算，保证GMV=UV×CVR×AOV精确闭合。
def funnel_rows(gmv_by_month):
    rows = []
    for m in ['2026-07', '2026-08', '2026-09']:
        gmv = gmv_by_month[m]
        orders = int((gmv / Decimal('160')).quantize(Decimal('1')))
        uv = int((D(orders) / Decimal('0.032')).quantize(Decimal('1')))
        cvr = D(orders) / D(uv)
        aov = gmv / D(orders)
        assert q2(D(uv) * cvr * aov) == q2(gmv)
        rows.append({'month': m, 'gmv': gmv, 'uv': uv, 'orders': orders, 'cvr': cvr, 'aov': aov})
    return rows


BASELINE_FUNNEL = funnel_rows(MONTHLY_BASELINE)
# 目标月度按同一方法闭合
TARGET_FUNNEL = funnel_rows(TARGET_MONTHLY)

# 会员容量利用
member_usage = []
for event in [e for e in FIXED_EVENTS if e['type'] == '会员日']:
    month = event['start'].strftime('%Y-%m')
    inc = final_calc[event['id']]['inc_gmv']
    cap = MEMBER_CAPACITY[month]
    member_usage.append({'event': event['id'], 'month': month, 'inc_gmv': inc, 'capacity': cap, 'utilization': inc / cap, 'pass': inc <= cap})

# ============ 附件01 ============
def build_attachment1():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '经营目标与口径'
    rows = [
        ('Q3周期', '2026-07-01~2026-09-30', '92天；经营周W01~W13，W13为8天关账周'),
        ('Q3 GMV目标', f'{money(TARGET_GMV)}元', '月度目标合计；较2025Q3实际45,900,000元增长' + f'{pct1(TARGET_YOY)}%'),
        ('7月目标', f'{money(TARGET_MONTHLY["2026-07"])}元', '暑期高频复购+第一波清仓'),
        ('8月目标', f'{money(TARGET_MONTHLY["2026-08"])}元', '会员复购+七夕主题+季中清仓'),
        ('9月目标', f'{money(TARGET_MONTHLY["2026-09"])}元', '99平台锚点+季末收口'),
        ('活动预算上限', f'{money(BUDGET_CAP)}元', '含固定费用+预期GMV×变动费率；平台锚点和触发清仓优先'),
        ('GMV口径', 'GMV=UV×转化率×客单价；品类GMV=销量×ASP', '两条链均在交付物目标桥中勾稽'),
    ]
    write_table(ws, '棉朵BloomBaby 2026Q3经营目标与口径', ['项目', '数值', '说明'], rows, [24, 28, 70])

    ws = wb.create_sheet('经营周日历')
    rows = [(w['week'], dstr(w['start']), dstr(w['end']), w['days'], '周基线按天等分；跨周活动按实际落在每天的日期拆分') for w in WEEKS]
    write_table(ws, '2026Q3经营周日历', ['经营周', '开始日', '结束日', '天数', '拆分口径'], rows, [12, 14, 14, 10, 70])

    ws = wb.create_sheet('品类周度基线')
    rows = []
    for wi, w in enumerate(WEEKS):
        for cat in CATEGORIES:
            units = WEEK_UNITS[cat][wi]
            rows.append((w['week'], dstr(w['start']), dstr(w['end']), cat, CAT_DATA[cat]['role'], units, float(CAT_DATA[cat]['asp']), f2(D(units) * CAT_DATA[cat]['asp']), CAT_DATA[cat]['index'][wi]))
    write_table(ws, '品类周度无活动基线', ['经营周', '开始日', '结束日', '品类', '品类角色', '基准销量(件)', '基准ASP(元/件)', '基准GMV(元)', '季节指数'], rows, [10, 13, 13, 14, 18, 15, 15, 16, 12])

    ws = wb.create_sheet('渠道占比')
    rows = [(cat, CAT_DATA[cat]['role'], *[float(CHANNEL_SHARE[cat][ch]) for ch in CHANNELS], '合计=100%；活动限定渠道时按占比取基线，不做需求重分配') for cat in CATEGORIES]
    write_table(ws, '品类×渠道销售占比', ['品类', '品类角色'] + CHANNELS + ['口径'], rows, [14, 18, 14, 14, 14, 14, 70])

    ws = wb.create_sheet('基线流量漏斗')
    rows = [(r['month'], f2(r['gmv']), r['uv'], r['orders'], f4(r['cvr']), f4(r['aov']), 'GMV=UV×转化率×客单价；订单数取整，转化率/AOV倒算闭合') for r in BASELINE_FUNNEL]
    write_table(ws, '无活动基线GMV流量漏斗', ['月份', '基线GMV(元)', 'UV', '订单数', '转化率', '客单价(元)', '勾稽说明'], rows, [12, 16, 12, 12, 12, 14, 72])

    ws = wb.create_sheet('目标流量漏斗')
    rows = [(r['month'], f2(r['gmv']), r['uv'], r['orders'], f4(r['cvr']), f4(r['aov']), f'2025Q3基数{money(TARGET_YOY_BASE)}元；Q3目标同比{pct1(TARGET_YOY)}%') for r in TARGET_FUNNEL]
    write_table(ws, 'Q3目标GMV流量漏斗', ['月份', '目标GMV(元)', '目标UV', '目标订单数', '目标转化率', '目标客单价(元)', '同比/依据'], rows, [12, 16, 12, 12, 12, 14, 72])

    ws = wb.create_sheet('目标拆解依据')
    rhythm = {
        '2026-07': '暑期高频复购+会员日+纸尿裤品类日+玩具第一清仓脉冲',
        '2026-08': '会员复购+辅食品类日+出行季中清仓+七夕主题场',
        '2026-09': '99平台锚点+会员日+季末库存收口',
    }
    rows = []
    for m in ['2026-07', '2026-08', '2026-09']:
        rows.append((
            m, f2(TARGET_YOY_MONTHLY_BASE[m]), f4(MONTHLY_BASELINE[m] / BASELINE_GMV),
            f2(MONTHLY_BASELINE[m]), f2(MONTHLY_INC_GMV[m]), f4(MONTHLY_INC_GMV[m] / TOTAL_INC_GMV),
            f2(TARGET_MONTHLY[m]), f4(TARGET_MONTHLY[m] / TARGET_GMV), f4(TARGET_MONTHLY[m] / TARGET_YOY_MONTHLY_BASE[m] - Decimal('1')),
            f2(TARGET_MONTHLY[m] - MONTHLY_BASELINE[m]), rhythm[m]
        ))
    write_table(ws, '月度目标拆解：同比基数×季节指数×活动权重', ['月份', '2025月基数(元)', '基线季节权重', '2026基线GMV(元)', '入选活动增量(元)', '活动增量权重', '目标GMV(元)', '目标权重', '目标同比', '目标所需增量(元)', '节奏依据'], rows, [12, 17, 14, 17, 17, 14, 17, 12, 12, 17, 62])
    save_wb(wb, os.path.join(ATT, '附件01_Q3经营目标与周度基线.xlsx'))


# ============ 附件02 ============
def build_attachment2():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '固定节奏锚点'
    rows = []
    for e in FIXED_EVENTS:
        rows.append((e['id'], e['name'], e['type'], dstr(e['start']), dstr(e['end']), '/'.join(e['cats']), '/'.join(e['channels']), '固定', e['priority'], e['note']))
    write_table(ws, '固定节奏锚点（平台+会员日）', ['ID', '活动', '类型', '开始', '结束', '品类scope', '渠道scope', '排期属性', '优先级', '说明'], rows, [10, 24, 12, 13, 13, 42, 48, 10, 10, 48])

    ws = wb.create_sheet('自营候选活动库')
    rows = []
    for e in CANDIDATES:
        rows.append((e['id'], e['name'], e['type'], dstr(e['start']), dstr(e['end']), '/'.join(e['cats']), '/'.join(e['channels']), json.dumps({c: float(val_for(e['unit_uplift'], c)) for c in e['cats']}, ensure_ascii=False), float(e['price_factor']), float(e['rate']), float(e['fixed_cost']), e['priority'], e['note']))
    write_table(ws, '自营候选活动库', ['ID', '活动', '类型', '开始', '结束', '品类scope', '渠道scope', '销量uplift', '价格系数', '变动预算费率', '固定费用(元)', '优先级', '说明'], rows, [10, 26, 10, 13, 13, 34, 48, 42, 12, 14, 14, 10, 46])

    ws = wb.create_sheet('固定锚点参数')
    rows = []
    for e in FIXED_EVENTS:
        rows.append((e['id'], json.dumps({c: float(val_for(e['unit_uplift'], c)) for c in e['cats']}, ensure_ascii=False), float(e['price_factor']), float(e['rate']), float(e['fixed_cost']), 'GMV乘数=(1+销量uplift)×价格系数'))
    write_table(ws, '固定锚点量价参数', ['ID', '分品类销量uplift', '价格系数', '变动预算费率', '固定费用(元)', '公式'], rows, [12, 72, 12, 14, 14, 52])

    ws = wb.create_sheet('候选优先级说明')
    rows = [
        ('100', '固定锚点', '平台日期/每月会员节奏，先占位先保障预算'),
        ('90', '清仓候选', '必须触发库存线才入选；触发后优先级高于普通品类/主题场'),
        ('60', '品类日候选', '通过冲突、合规与库存门禁后参与预算效率排序'),
        ('40', '主题场候选', '通过硬门槛后参与预算效率排序'),
    ]
    write_table(ws, '候选优先级说明', ['优先级', '类型', '使用方式'], rows, [12, 16, 80])
    save_wb(wb, os.path.join(ATT, '附件02_Q3活动候选库.xlsx'))


# ============ 附件03 ============
def build_attachment3():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '期初库存与阈值'
    rows = []
    for cat in CATEGORIES:
        r = INVENTORY_RULES[cat]
        first_cover = INITIAL_STOCK[cat] / D(WEEK_UNITS[cat][0])
        rows.append((cat, CAT_DATA[cat]['role'], float(INITIAL_STOCK[cat]), f4(first_cover), float(r['category_min_cover']), float(r['member_min_cover']), float(r['member_post_cover']), float(r['post_safety_cover']), float(r['clearance_trigger_cover']) if r['clearance_trigger_cover'] < 100 else '禁止', '是' if r['clearance_allowed'] else '否', float(r['target_max_cover'])))
    write_table(ws, '2026-06-30期末/2026-07-01期初库存与水位阈值', ['品类', '角色', '期初库存(件)', '首周覆盖周数', '品类日前覆门槛', '会员/平台前覆门槛', '会员/平台后覆门槛', '活动后安全覆盖', '清仓触发覆盖', '允许清仓', '目标最高覆盖'], rows, [14, 18, 15, 14, 15, 17, 17, 15, 15, 10, 14])

    ws = wb.create_sheet('周度到货计划')
    rows = []
    for wi, w in enumerate(WEEKS):
        for cat in CATEGORIES:
            rows.append((w['week'], dstr(w['start']), cat, INBOUND_UNITS[(cat, wi)], float(INBOUND_RATIO[cat][wi]), WEEK_UNITS[cat][wi], '周首到货；当日先入库再扣减销量'))
    write_table(ws, 'Q3周度到货计划', ['经营周', '到货日', '品类', '到货量(件)', '到货/周基准销量', '周基准销量(件)', '口径'], rows, [10, 13, 14, 14, 18, 16, 48])

    ws = wb.create_sheet('重点SKU库存')
    sku_rows = [
        ('BB-DP-M62', '纸尿裤', '柔薄纸尿裤M62片', 18200, '引流', '高频复购；不断货优先'),
        ('BB-DP-L54', '纸尿裤', '柔薄纸尿裤L54片', 16800, '引流', '高频复购；不断货优先'),
        ('BB-MK-2-800', '奶粉', '较大婴儿配方奶粉2段800g', 5200, '利润', '供给受限；不做清仓'),
        ('BB-MK-3-800', '奶粉', '幼儿配方奶粉3段800g', 3600, '利润', '供给受限；不做清仓'),
        ('BB-FD-RICE', '辅食', '婴幼儿强化铁米粉', 12200, '利润/成长', '辅食喂养日主推'),
        ('BB-FD-SNACK', '辅食', '溶豆零食组合', 8800, '利润/成长', '七夕主题场搭赠'),
        ('BB-BC-SHAMPOO', '洗护', '婴儿洗发沐浴二合一', 14800, '形象', '夏季库存偏高但未达清仓线'),
        ('BB-BC-SUN', '洗护', '婴童防晒乳', 9200, '形象', '季末需求回落，观察'),
        ('BB-TY-BLOCK', '玩具', '大颗粒积木桶', 11200, '清仓', '暑期清仓主力'),
        ('BB-TY-PUZZLE', '玩具', '早教拼图套装', 9600, '清仓', '暑期清仓主力'),
        ('BB-TR-STROLLER', '出行装备', '轻便折叠婴儿车', 5200, '季末清仓', '高客单季末库存压力'),
        ('BB-TR-CARSEAT', '出行装备', '儿童安全座椅', 4300, '季末清仓', '高客单季末库存压力'),
    ]
    rows = [(a, b, c, d, e, f) for a, b, c, d, e, f in sku_rows]
    write_table(ws, '重点SKU库存与角色', ['SKU', '品类', 'SKU名称', '库存量(件)', '货品角色', '排期提示'], rows, [18, 12, 28, 14, 14, 56])
    save_wb(wb, os.path.join(ATT, '附件03_Q3库存快照与到货计划.xlsx'))


# ============ 附件04 ============
def build_attachment4():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '规则集'
    rows = [
        ('R-01', '周期与拆分', 'Q3=2026-07-01~2026-09-30；W01~W12为7天，W13为8天；周基线按天等分，跨周活动按实际日期拆分'),
        ('R-02', '固定节奏', '99划算节2026-09-08~09-11为平台锚点必排；每月18日前后会员日1场，Q3排07-17~19、08-18~20、09-18~20'),
        ('R-03', '冻结带', '平台锚点前后各3天即2026-09-05~09-14为自营活动冻结带，任何自营活动日期不得触碰'),
        ('R-04', '冲突与间隔', '同一渠道且同一品类的活动不得重叠；两场活动开始日与上一场结束日相差<4天判为间隔不足；冲突在预算评分前处理'),
        ('R-05', '节奏门禁', '每自然周最多1场同品类品类日；同品类季度最多1场品类日；清仓开始日间隔≥14天；每自然月最多1场会员日'),
        ('R-06', '价格合规', '品类日/主题场价格系数≥0.88；会员日0.95；99平台锚点0.93；清仓可低于0.88，但奶粉和纸尿裤禁止清仓'),
        ('R-07', '库存覆盖公式', '覆盖周数=活动前一日库存÷(活动开始后最多7天无活动日均基准销量×7)；活动后覆盖用活动结束日库存除以同一分母'),
        ('R-08', '非清仓门禁', '品类日/主题场活动前覆盖须≥品类门槛，活动后覆盖须≥安全覆盖；奶粉品类日前覆门槛2.5周，其余2.0周。会员/平台锚点前覆须≥1.8周、后覆须≥1.0周；未达只剔除该品类scope'),
        ('R-09', '清仓触发', '清仓仅对允许清仓品类开放；活动前覆盖≥6.0周或无新增候选的季末覆盖≥4.0周才触发（按固定锚点+已触发清仓承诺量模拟）；多品类候选逐品类判定，未触发品类从scope剔除'),
        ('R-10', '量价公式', '预期GMV=窗口基线GMV×(1+销量uplift)×价格系数；GMV增量=预期GMV-基线GMV；增量销量=窗口基线销量×销量uplift'),
        ('R-11', '预算公式', '活动预算=固定费用+预期GMV×变动预算费率；效率=GMV增量÷预算；总预算上限400,000元，固定锚点与触发清仓优先'),
        ('R-12', '效率筛选', '非清仓硬通过活动按效率降序贪心入选；轮到某活动但剩余额度不足时跳过且不复活'),
        ('R-13', '会员容量', '会员日增量GMV不得超过当月会员增量容量；容量=Σ会员层人数×月活跃指数×响应率×增量客单'),
        ('R-14', '目标闭环', '计划GMV=无活动基线GMV+入选活动GMV增量；须核对目标达成率、预算使用率与期末库存风险'),
    ]
    write_table(ws, 'Q3滚动排期与库存联动规则', ['规则', '主题', '内容'], rows, [10, 18, 110])

    ws = wb.create_sheet('库存阈值矩阵')
    rows = []
    for cat in CATEGORIES:
        r = INVENTORY_RULES[cat]
        rows.append((cat, float(r['category_min_cover']), float(r['member_min_cover']), float(r['member_post_cover']), float(r['post_safety_cover']), float(r['clearance_trigger_cover']) if r['clearance_trigger_cover'] < 100 else '禁止', '是' if r['clearance_allowed'] else '否', float(r['target_max_cover'])))
    write_table(ws, '品类库存阈值矩阵', ['品类', '品类日前覆门槛', '会员/平台前覆门槛', '会员/平台后覆门槛', '活动后安全覆盖', '清仓触发覆盖', '允许清仓', '目标最高覆盖'], rows, [14, 16, 18, 17, 16, 16, 12, 14])

    ws = wb.create_sheet('冲突判定示例')
    rows = [
        ('正例1', 'CL-01玩具清仓与CD-02奶粉品类日日期接近', '品类不同，不构成同一渠道同一品类冲突'),
        ('正例2', 'CL-04季末清仓2026-09-24开始，MB-09于09-20结束', '间隔4天，达到≥4天门槛'),
        ('反例1', 'CD-04洗护品类日2026-08-21开始，MB-08于08-20结束', '间隔1天<4天，且品类/渠道交集成立，剔除'),
        ('反例2', 'CD-05于2026-09-05结束', '触碰99冻结带起点，剔除'),
    ]
    write_table(ws, '冲突判定示例', ['类型', '案例', '判定'], rows, [12, 66, 76])
    save_wb(wb, os.path.join(ATT, '附件04_滚动排期与库存联动规则.xlsx'))


# ============ 附件05 ============
def build_attachment5():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '会员分层容量'
    rows = []
    for tier, n, resp, spend in MEMBER_TIERS:
        rows.append((tier, n, float(resp), float(spend), f2(D(n) * resp * spend), '月容量再乘月活跃指数'))
    write_table(ws, '会员分层与增量容量参数', ['会员层', '会员人数', '响应率', '增量客单(元)', '7月基准容量(元)', '说明'], rows, [16, 14, 12, 15, 18, 52])

    ws = wb.create_sheet('月度会员容量')
    rows = []
    for m, idx in MEMBER_MONTH_INDEX.items():
        base = sum(D(n) * resp * spend for _, n, resp, spend in MEMBER_TIERS)
        rows.append((m, float(idx), f2(base), f2(MEMBER_CAPACITY[m]), '容量=Σ人数×月活跃指数×响应率×增量客单'))
    write_table(ws, '月度会员增量GMV容量', ['月份', '月活跃指数', '基准容量(元)', '当月容量(元)', '公式'], rows, [12, 14, 18, 18, 70])

    ws = wb.create_sheet('预算费用参数')
    rows = []
    for e in ALL_EVENTS:
        rows.append((e['id'], e['name'], e['type'], float(e['fixed_cost']), float(e['rate']), '预算=固定费用+预期GMV×变动费率；固定费用含页面/券包/直播/仓配加班'))
    write_table(ws, '活动预算费用参数', ['ID', '活动', '类型', '固定费用(元)', '变动费率', '说明'], rows, [10, 28, 12, 14, 12, 78])

    ws = wb.create_sheet('渠道资源约束')
    rows = [
        ('天猫旗舰店', '会员页+品类页+主题会场', '同品类同档期只能1个价格动作', '平台锚点优先'),
        ('京东自营', '秒杀/PLUS/品类券', '奶粉券需遵守价格秩序', '不做奶粉清仓'),
        ('抖音旗舰店', '直播间+短视频投流', '直播档期每天最多1个主题', '七夕与开学季共享素材'),
        ('微信小程序', '会员私域+社群券', '会员日为固定节奏', '容量按会员分层校验'),
    ]
    write_table(ws, '渠道资源与价格约束', ['渠道', '资源位', '约束', '排期提示'], rows, [18, 34, 46, 46])
    save_wb(wb, os.path.join(ATT, '附件05_会员分层与预算价格参数.xlsx'))


def event_inc_budget_in_range(event, range_start, range_end):
    inc_gmv = D0
    expected_gmv = D0
    for cat in event['scope']:
        chsum = channel_sum(cat, event['channels'])
        unit_uplift = val_for(event['unit_uplift'], cat)
        price_factor = val_for(event['price_factor'], cat)
        multiplier = (Decimal('1') + unit_uplift) * price_factor
        for day in iter_days(max(event['start'], range_start), min(event['end'], range_end)) if max(event['start'], range_start) <= min(event['end'], range_end) else []:
            base = DAILY[day][cat]['gmv'] * chsum
            expected_gmv += base * multiplier
            inc_gmv += base * (multiplier - Decimal('1'))
    budget = expected_gmv * event['rate']
    if event['start'] >= range_start and event['start'] <= range_end:
        budget += event['fixed_cost']
    return inc_gmv, budget


# ============ 交付物 ============
def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '日历总览'
    rows = []
    for e in sorted(ALL_EVENTS, key=lambda x: (x['start'], x['id'])):
        c = final_calc[e['id']]
        rows.append((
            e['id'], e['name'], e['type'], dstr(e['start']), dstr(e['end']), '/'.join(e['scope']) if e['id'] in accepted_ids or e['status'] != '未入选' else '/'.join(e['cats']),
            '/'.join(e['channels']), e['status'], '；'.join(e['reasons']) if e['reasons'] else e['note'],
            f2(c['baseline_gmv']), f2(c['expected_gmv']), f2(c['inc_gmv']), f2(c['inc_units']), f2(c['budget']), f4(c['efficiency'])
        ))
    rows.append(('合计', '入选口径', '', '', '', '', '', '', '', f2(TOTAL_BASE_WINDOW_GMV), f2(TOTAL_EXPECTED_GMV), f2(TOTAL_INC_GMV), f2(TOTAL_INC_UNITS), f2(TOTAL_BUDGET), ''))
    write_table(ws, '2026Q3滚动活动日历总览', ['ID', '活动', '类型', '开始', '结束', '执行品类scope', '渠道', '状态', '取舍/原因', '窗口基线GMV(元)', '预期GMV(元)', 'GMV增量(元)', '增量销量(件)', '预算(元)', '效率'], rows, [10, 26, 10, 13, 13, 34, 46, 16, 60, 17, 17, 17, 15, 15, 10])

    ws = wb.create_sheet('周度滚动日历')
    rows = []
    for w in WEEKS:
        evs = [e for e in accepted if e['start'] <= w['end'] and w['start'] <= e['end']]
        week_parts = [event_inc_budget_in_range(e, w['start'], w['end']) for e in evs]
        inc = sum((x[0] for x in week_parts), D0)
        bud = sum((x[1] for x in week_parts), D0)
        risk = []
        for wr in [x for x in final_weekly if x['week'] == w['week']]:
            if wr['cat'] == '奶粉' and wr['end_cover'] < Decimal('1.8'):
                risk.append('奶粉低水位')
            if wr['cat'] in {'玩具', '出行装备'} and wr['end_cover'] > Decimal('4.0'):
                risk.append(wr['cat'] + '高库存')
        rows.append((w['week'], dstr(w['start']), dstr(w['end']), '；'.join(f'{e["id"]}{e["name"]}' for e in evs) or '无活动/回补内容种草', len(evs), f2(inc), f2(bud), '；'.join(sorted(set(risk))) or '无红色风险'))
    write_table(ws, '周度滚动日历', ['经营周', '开始', '结束', '排期活动', '活动数', '周分摊GMV增量(元)', '周分摊预算(元)', '库存风险'], rows, [10, 13, 13, 76, 10, 18, 16, 42])

    ws = wb.create_sheet('活动测算明细')
    rows = []
    for e in sorted(ALL_EVENTS, key=lambda x: (x['start'], x['id'])):
        for p in final_calc[e['id']]['parts']:
            for ch in e['channels']:
                ch_share = CHANNEL_SHARE[p['cat']][ch]
                scale = ch_share / p['channel_share'] if p['channel_share'] else D0
                rows.append((e['id'], e['name'], e['status'], p['cat'], ch, float(ch_share), f2(p['base_gmv'] * scale), float(p['unit_uplift']), float(p['price_factor']), f4(p['gmv_multiplier']), f2(p['expected_gmv'] * scale), f2(p['inc_gmv'] * scale), f2(p['inc_units'] * scale)))
    write_table(ws, '活动×品类×渠道测算明细', ['ID', '活动', '状态', '品类', '渠道', '渠道占比', '基线GMV(元)', '销量uplift', '价格系数', 'GMV乘数', '预期GMV(元)', 'GMV增量(元)', '增量销量(件)'], rows, [10, 24, 16, 12, 16, 12, 16, 12, 12, 12, 16, 16, 15])

    ws = wb.create_sheet('库存联动模拟')
    rows = []
    for r in final_weekly:
        status = '正常'
        if r['cat'] == '奶粉' and r['end_cover'] < Decimal('1.8'):
            status = '低水位'
        elif r['cat'] in {'玩具', '出行装备'} and r['end_cover'] > Decimal('4.0'):
            status = '高库存'
        rows.append((r['week'], dstr(r['start']), dstr(r['end']), r['cat'], f2(r['start_stock']), f2(r['inbound']), f2(r['base_use']), f2(r['activity_inc_use']), f2(r['end_stock']), f4(r['end_cover']), status))
    write_table(ws, '库存周度模拟（入库-基线销量-活动增量销量）', ['经营周', '开始', '结束', '品类', '期初库存(件)', '到货(件)', '基线销量(件)', '活动增量销量(件)', '期末库存(件)', '期末覆盖周数', '状态'], rows, [10, 13, 13, 14, 15, 13, 15, 17, 15, 14, 12])

    ws = wb.create_sheet('取舍与冲突说明')
    rows = []
    for e in sorted(CANDIDATES, key=lambda x: (x['start'], x['id'])):
        inv_text = []
        for cat, x in e['inventory'].items():
            if 'post_cover_if_alone' in x:
                inv_text.append(f'{cat}:前覆{f4(x["pre_cover"])}周/后覆{f4(x["post_cover_if_alone"])}周')
            else:
                inv_text.append(f'{cat}:前覆{f4(x["pre_cover"])}周/承诺日历季末{f4(x["projected_end_cover_committed"])}周')
        rows.append((e['id'], e['name'], e['type'], dstr(e['start']), dstr(e['end']), e['status'], '；'.join(e['reasons']) if e['reasons'] else '通过硬门槛', '；'.join(inv_text), e['note']))
    write_table(ws, '候选取舍、冲突与库存证据', ['ID', '活动', '类型', '开始', '结束', '状态', '硬规则原因', '库存证据', '备注'], rows, [10, 28, 10, 13, 13, 16, 72, 72, 56])

    ws = wb.create_sheet('固定锚点品类剔除')
    if fixed_exclusions:
        rows = [(x['event'], x['cat'], f4(x['pre_cover']), f4(x['post_cover_if_joined']), float(x['required_pre']), float(x['required_post']), x['reason']) for x in fixed_exclusions]
    else:
        rows = [('无', '无', '', '', '', '', '固定锚点全品类通过库存门禁')]
    write_table(ws, '固定锚点品类级库存剔除', ['活动', '品类', '活动前覆盖(周)', '若参加后覆盖(周)', '前覆门槛', '后覆门槛', '处理'], rows, [12, 14, 18, 18, 12, 12, 72])

    ws = wb.create_sheet('目标桥与预算勾稽')
    rows = [
        ('无活动基线GMV', f2(BASELINE_GMV), '附件01品类销量×ASP合计'),
        ('固定锚点GMV增量', f2(sum_calc(FIXED_EVENTS, 'inc_gmv')), '会员日+99平台锚点'),
        ('触发清仓GMV增量', f2(sum_calc(clearance_accepted, 'inc_gmv')), '库存触发后优先排期'),
        ('效率入选品类/主题GMV增量', f2(sum_calc(selected_discretionary, 'inc_gmv')), '预算效率贪心入选'),
        ('GMV增量合计', f2(TOTAL_INC_GMV), '三类合计'),
        ('计划GMV', f2(PLANNED_GMV), '基线+增量'),
        ('Q3目标GMV', f2(TARGET_GMV), '附件01目标'),
        ('目标达成率', f4(TARGET_ATTAIN), '计划GMV÷目标GMV'),
        ('预算合计', f2(TOTAL_BUDGET), '入选活动固定费用+预期GMV×变动费率'),
        ('预算上限', f2(BUDGET_CAP), '附件01/04'),
        ('预算使用率', f4(BUDGET_USE_RATE), '预算合计÷预算上限'),
        ('预算余额', f2(BUDGET_CAP - TOTAL_BUDGET), '上限-合计'),
    ]
    write_table(ws, 'Q3目标桥与预算勾稽', ['项目', '数值', '口径'], rows, [30, 20, 76])

    ws = wb.create_sheet('会员容量校验')
    rows = []
    for x in member_usage:
        rows.append((x['event'], x['month'], f2(x['inc_gmv']), f2(x['capacity']), f4(x['utilization']), '通过' if x['pass'] else '超容量'))
    write_table(ws, '会员日增量容量校验', ['会员日', '月份', '测算GMV增量(元)', '会员容量(元)', '容量利用率', '结论'], rows, [12, 12, 20, 20, 14, 12])

    ws = wb.create_sheet('口径说明')
    rows = [
        ('金额', '人民币元；工作表金额为测算值，展示保留2位小数'),
        ('基线拆分', '周基准销量按经营周天数等分到每天；跨周活动按实际日期合计'),
        ('量价公式', '预期GMV=基线GMV×(1+销量uplift)×价格系数；库存扣减使用销量uplift而非GMV uplift'),
        ('库存公式', '期末库存=期初库存+周首到货-基线销量-活动增量销量；覆盖周数分母为活动开始后最多7天无活动日均基准销量×7'),
        ('渠道口径', '活动限定渠道时按品类渠道占比取基线，不把排除渠道需求重分配到入选渠道'),
        ('预算口径', '预算=固定费用+预期GMV×变动费率；效率=GMV增量÷预算'),
        ('计划闭环', f'计划GMV={money(PLANNED_GMV)}=基线{money(BASELINE_GMV)}+增量{money(TOTAL_INC_GMV)}；预算{money(TOTAL_BUDGET)}≤上限{money(BUDGET_CAP)}'),
    ]
    write_table(ws, '口径说明', ['主题', '说明'], rows, [22, 110])
    save_wb(wb, os.path.join(DEL, '2026Q3滚动活动日历与库存联动表.xlsx'))


# ============ 统计证据 ============
def write_stats():
    event_stats = {}
    for e in sorted(ALL_EVENTS, key=lambda x: (x['start'], x['id'])):
        c = final_calc[e['id']]
        event_stats[e['id']] = {
            'name': e['name'], 'type': e['type'], 'start': dstr(e['start']), 'end': dstr(e['end']),
            'status': e['status'], 'scope': e['scope'] if e['id'] in accepted_ids else e['cats'],
            'channels': e['channels'], 'reasons': e['reasons'],
            'baseline_gmv': f2(c['baseline_gmv']), 'expected_gmv': f2(c['expected_gmv']),
            'inc_gmv': f2(c['inc_gmv']), 'inc_units': f2(c['inc_units']),
            'budget': f2(c['budget']), 'efficiency': f4(c['efficiency']),
            'inventory': {
                cat: {k: (f4(v) if isinstance(v, Decimal) and k != 'trigger' and k != 'pass' else v) for k, v in x.items()}
                for cat, x in e['inventory'].items()
            },
        }
    end_inventory = {}
    for cat in CATEGORIES:
        final_stock = final_daily[-1]['stock'][cat]
        end_cover = cover_weeks(final_stock, cat, QEND - timedelta(days=6))
        end_inventory[cat] = {'end_stock': f2(final_stock), 'end_cover': f4(end_cover), 'initial_stock': float(INITIAL_STOCK[cat]), 'inbound_total': sum(INBOUND_UNITS[(cat, i)] for i in range(13)), 'baseline_units': BASELINE_CATEGORY_UNITS[cat]}
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby 2026Q3滚动活动日历；会员日/品类日/清仓节奏+库存水位联动',
        'meta': {'meta_hit': True, 'ability_options_source': '参考包ability文本6个条目，pick全选合成[6/6]', 'ability_pick': [0, 1, 2, 3, 4, 5]},
        'calendar': {'start': dstr(QSTART), 'end': dstr(QEND), 'days': 92, 'weeks': {w['week']: {'start': dstr(w['start']), 'end': dstr(w['end']), 'days': w['days']} for w in WEEKS}, 'freeze': [dstr(FREEZE_START), dstr(FREEZE_END)]},
        'baseline': {
            'gmv_total': f2(BASELINE_GMV),
            'gmv_by_category': {c: f2(BASELINE_CATEGORY_GMV[c]) for c in CATEGORIES},
            'units_by_category': BASELINE_CATEGORY_UNITS,
            'monthly_gmv': {m: f2(MONTHLY_BASELINE[m]) for m in sorted(MONTHLY_BASELINE)},
            'monthly_inc_gmv': {m: f2(MONTHLY_INC_GMV[m]) for m in ['2026-07', '2026-08', '2026-09']},
            'monthly_planned_gmv': {m: f2(MONTHLY_BASELINE[m] + MONTHLY_INC_GMV[m]) for m in ['2026-07', '2026-08', '2026-09']},
            'funnel': [{**r, 'gmv': f2(r['gmv']), 'cvr': f4(r['cvr']), 'aov': f4(r['aov'])} for r in BASELINE_FUNNEL],
        },
        'target': {
            'q3_gmv': float(TARGET_GMV), 'monthly': {m: float(v) for m, v in TARGET_MONTHLY.items()},
            'yoy_base': float(TARGET_YOY_BASE), 'yoy_rate': f4(TARGET_YOY),
            'monthly_yoy_base': {m: float(v) for m, v in TARGET_YOY_MONTHLY_BASE.items()},
            'monthly_breakdown': {
                m: {
                    'baseline_gmv': f2(MONTHLY_BASELINE[m]), 'inc_gmv': f2(MONTHLY_INC_GMV[m]),
                    'planned_gmv': f2(MONTHLY_BASELINE[m] + MONTHLY_INC_GMV[m]), 'target_gmv': float(TARGET_MONTHLY[m]),
                    'baseline_weight': f4(MONTHLY_BASELINE[m] / BASELINE_GMV), 'inc_weight': f4(MONTHLY_INC_GMV[m] / TOTAL_INC_GMV),
                    'target_weight': f4(TARGET_MONTHLY[m] / TARGET_GMV), 'target_yoy': f4(TARGET_MONTHLY[m] / TARGET_YOY_MONTHLY_BASE[m] - Decimal('1')),
                    'required_inc': f2(TARGET_MONTHLY[m] - MONTHLY_BASELINE[m]),
                } for m in ['2026-07', '2026-08', '2026-09']
            },
            'planned_gmv': f2(PLANNED_GMV), 'attainment': f4(TARGET_ATTAIN),
        },
        'inventory': end_inventory,
        'events': event_stats,
        'selection': {
            'accepted_ids': sorted(accepted_ids), 'fixed_ids': [e['id'] for e in FIXED_EVENTS],
            'clearance_accepted_ids': [e['id'] for e in clearance_accepted],
            'discretionary_selected_ids': [e['id'] for e in selected_discretionary],
            'rejected_ids': [e['id'] for e in CANDIDATES if e['status'] == '未入选'],
        },
        'totals': {
            'base_window_gmv': f2(TOTAL_BASE_WINDOW_GMV), 'expected_gmv': f2(TOTAL_EXPECTED_GMV),
            'inc_gmv': f2(TOTAL_INC_GMV), 'inc_units': f2(TOTAL_INC_UNITS),
            'budget': f2(TOTAL_BUDGET), 'budget_cap': float(BUDGET_CAP), 'budget_balance': f2(BUDGET_CAP - TOTAL_BUDGET), 'budget_use_rate': f4(BUDGET_USE_RATE),
            'fixed_inc_gmv': f2(sum_calc(FIXED_EVENTS, 'inc_gmv')), 'fixed_budget': f2(sum_calc(FIXED_EVENTS, 'budget')),
            'clearance_inc_gmv': f2(sum_calc(clearance_accepted, 'inc_gmv')), 'clearance_budget': f2(sum_calc(clearance_accepted, 'budget')),
            'discretionary_inc_gmv': f2(sum_calc(selected_discretionary, 'inc_gmv')), 'discretionary_budget': f2(sum_calc(selected_discretionary, 'budget')),
            'gmv_equation': f'{money(BASELINE_GMV)}+{money(TOTAL_INC_GMV)}={money(PLANNED_GMV)}',
            'budget_equation': f'{money(sum_calc(FIXED_EVENTS, "budget"))}+{money(sum_calc(clearance_accepted, "budget"))}+{money(sum_calc(selected_discretionary, "budget"))}={money(TOTAL_BUDGET)}',
        },
        'member_capacity': [{**x, 'inc_gmv': f2(x['inc_gmv']), 'capacity': f2(x['capacity']), 'utilization': f4(x['utilization'])} for x in member_usage],
        'fixed_scope_exclusions': fixed_exclusions,
        'fixed_participation_exceptions': [x for x in fixed_participation if not x['pass']],
    }
    def jsonable(x):
        if isinstance(x, Decimal):
            return f4(x)
        if isinstance(x, date):
            return dstr(x)
        if isinstance(x, dict):
            return {k: jsonable(v) for k, v in x.items()}
        if isinstance(x, (list, tuple)):
            return [jsonable(v) for v in x]
        return x

    path = os.path.join(HERE, 'stats.json')
    json.dump(jsonable(stats), open(path, 'w'), ensure_ascii=False, indent=2)
    print('write stats.json', os.path.getsize(path))


def main():
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    print('baseline_gmv', money(BASELINE_GMV))
    print('inc_gmv', money(TOTAL_INC_GMV))
    print('planned_gmv', money(PLANNED_GMV), 'attain', f4(TARGET_ATTAIN))
    print('budget', money(TOTAL_BUDGET), 'balance', money(BUDGET_CAP - TOTAL_BUDGET))
    print('accepted', sorted(accepted_ids))
    print('rejected', [e['id'] for e in CANDIDATES if e['status'] == '未入选'])


if __name__ == '__main__':
    main()
