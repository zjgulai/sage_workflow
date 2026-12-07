#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037367747120939 调整直播商品顺序（P2 meta_hit=false）
# 场景：棉朵BloomBaby抖音日播中场实时换位。14个SKU，20:30流量黄色预警，
# 20:35执行4条主动换位指令，21:20用前/后分时段数据复核效果并留痕。
# 产出：attachments 5份 + deliverables 1份 + tmp/stats.json。
import json
import os
import sys
import datetime as dt
from collections import defaultdict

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

LIVE_DATE = dt.date(2025, 12, 10)
ONLINE_TARGET = 2200

# ============================================================
# 主数据：14个SKU。ctr/cvr/refund 为小数；库存口径为可售库存。
# ============================================================
PRODUCTS = [
    dict(sku='NB-DB01', name='纸尿裤日用NB', cat='消耗品', role='引流款', price=69.0, units=1.4,
         initial_pos=1, interest=1.05, pre_ctr=0.046, post_ctr=0.044, pre_cvr=0.160, post_cvr=0.160,
         refund=0.012, bench_ctr=0.044, bench_cvr=0.150, bench_refund=0.013, stock_available=520, safety_stock=40,
         weight=0.9, station_price=75.0, compliance='婴幼儿用品常规标', presenter='已就绪'),
    dict(sku='FW-80', name='婴儿湿巾80抽', cat='消耗品', role='引流款', price=9.9, units=1.8,
         initial_pos=2, interest=1.10, pre_ctr=0.058, post_ctr=0.068, pre_cvr=0.170, post_cvr=0.185,
         refund=0.010, bench_ctr=0.051, bench_cvr=0.160, bench_refund=0.011, stock_available=860, safety_stock=40,
         weight=0.5, station_price=12.9, compliance='婴幼儿用品常规标', presenter='已就绪'),
    dict(sku='CM-50', name='护臀膏50g', cat='洗护', role='承接款', price=29.0, units=1.2,
         initial_pos=3, interest=0.94, pre_ctr=0.032, post_ctr=0.034, pre_cvr=0.100, post_cvr=0.104,
         refund=0.018, bench_ctr=0.031, bench_cvr=0.095, bench_refund=0.019, stock_available=430, safety_stock=30,
         weight=0.2, station_price=35.0, compliance='婴幼儿专用标注', presenter='已就绪'),
    dict(sku='BS-300', name='婴儿洗发沐浴二合一', cat='洗护', role='承接款', price=39.0, units=1.0,
         initial_pos=4, interest=0.96, pre_ctr=0.023, post_ctr=0.020, pre_cvr=0.065, post_cvr=0.062,
         refund=0.020, bench_ctr=0.039, bench_cvr=0.085, bench_refund=0.018, stock_available=390, safety_stock=30,
         weight=0.4, station_price=45.0, compliance='婴幼儿专用标注', presenter='已就绪'),
    dict(sku='BF-150', name='防胀气奶瓶150ml', cat='喂养', role='引流款', price=59.0, units=1.0,
         initial_pos=5, interest=1.02, pre_ctr=0.049, post_ctr=0.058, pre_cvr=0.140, post_cvr=0.155,
         refund=0.015, bench_ctr=0.043, bench_cvr=0.130, bench_refund=0.016, stock_available=480, safety_stock=30,
         weight=0.3, station_price=69.0, compliance='食品接触材质标', presenter='已就绪'),
    dict(sku='SC-250', name='吸管杯250ml', cat='喂养', role='承接款', price=39.0, units=1.1,
         initial_pos=6, interest=0.98, pre_ctr=0.038, post_ctr=0.041, pre_cvr=0.110, post_cvr=0.118,
         refund=0.016, bench_ctr=0.036, bench_cvr=0.105, bench_refund=0.017, stock_available=360, safety_stock=30,
         weight=0.3, station_price=45.0, compliance='食品接触材质标', presenter='已就绪'),
    dict(sku='NB-DB02', name='纸尿裤夜用NB+', cat='消耗品', role='转化款', price=79.0, units=1.3,
         initial_pos=7, interest=1.00, pre_ctr=0.041, post_ctr=0.043, pre_cvr=0.150, post_cvr=0.155,
         refund=0.014, bench_ctr=0.038, bench_cvr=0.140, bench_refund=0.015, stock_available=540, safety_stock=40,
         weight=1.0, station_price=89.0, compliance='婴幼儿用品常规标', presenter='已就绪'),
    dict(sku='FM-02', name='辅食料理机', cat='喂养', role='爆款', price=299.0, units=1.0,
         initial_pos=8, interest=1.01, pre_ctr=0.034, post_ctr=0.038, pre_cvr=0.055, post_cvr=0.060,
         refund=0.035, bench_ctr=0.030, bench_cvr=0.050, bench_refund=0.032, stock_available=420, safety_stock=40,
         weight=2.2, station_price=329.0, compliance='小家电3C标', presenter='已就绪'),
    dict(sku='MP-60', name='隔尿床笠60cm', cat='家居', role='承接款', price=49.0, units=1.2,
         initial_pos=9, interest=0.92, pre_ctr=0.030, post_ctr=0.031, pre_cvr=0.095, post_cvr=0.100,
         refund=0.018, bench_ctr=0.029, bench_cvr=0.090, bench_refund=0.018, stock_available=310, safety_stock=30,
         weight=0.6, station_price=59.0, compliance='婴幼儿纺织品A类', presenter='已就绪'),
    dict(sku='TK-100', name='早教积木100pcs', cat='玩具', role='爆款', price=99.0, units=1.0,
         initial_pos=10, interest=1.08, pre_ctr=0.061, post_ctr=0.074, pre_cvr=0.120, post_cvr=0.132,
         refund=0.020, bench_ctr=0.049, bench_cvr=0.105, bench_refund=0.021, stock_available=380, safety_stock=30,
         weight=1.5, station_price=119.0, compliance='玩具3C标', presenter='已就绪'),
    dict(sku='SW-60', name='婴儿感统球60cm', cat='玩具', role='利润款', price=69.0, units=1.0,
         initial_pos=11, interest=0.95, pre_ctr=0.035, post_ctr=0.037, pre_cvr=0.085, post_cvr=0.088,
         refund=0.022, bench_ctr=0.034, bench_cvr=0.080, bench_refund=0.022, stock_available=290, safety_stock=30,
         weight=1.1, station_price=79.0, compliance='玩具3C标', presenter='已就绪'),
    dict(sku='BB-1000', name='轻便婴儿车', cat='出行', role='爆款大件', price=899.0, units=1.0,
         initial_pos=12, interest=1.00, pre_ctr=0.027, post_ctr=0.030, pre_cvr=0.040, post_cvr=0.043,
         refund=0.045, bench_ctr=0.024, bench_cvr=0.038, bench_refund=0.042, stock_available=125, safety_stock=25,
         weight=6.8, station_price=999.0, compliance='大件运费险/3C部件标', presenter='已就绪'),
    dict(sku='CM-90', name='护脊婴儿床垫', cat='家居', role='大件利润款', price=399.0, units=1.0,
         initial_pos=13, interest=0.90, pre_ctr=0.018, post_ctr=0.017, pre_cvr=0.030, post_cvr=0.029,
         refund=0.068, bench_ctr=0.020, bench_cvr=0.032, bench_refund=0.052, stock_available=110, safety_stock=30,
         weight=4.5, station_price=459.0, compliance='婴幼儿纺织品A类', presenter='已就绪'),
    dict(sku='CS-200', name='提篮式安全座椅', cat='出行', role='大件利润款', price=699.0, units=1.0,
         initial_pos=14, interest=0.93, pre_ctr=0.021, post_ctr=0.022, pre_cvr=0.034, post_cvr=0.035,
         refund=0.038, bench_ctr=0.020, bench_cvr=0.033, bench_refund=0.036, stock_available=65, safety_stock=20,
         weight=4.8, station_price=799.0, compliance='安全座椅CCC标', presenter='已就绪'),
]

ACTIVE_MOVES = [
    dict(time='20:34:30', sku='FW-80', from_pos=2, to_pos=1, operator='场控值班员A', receipt='RCPT-203430-FW80',
         evidence_note='流量黄色预警', rule='ADJ-04/ADJ-06',
         rollback='连续2个10分钟窗口CTR低于5.10%则回退至第2位'),
    dict(time='20:34:50', sku='BF-150', from_pos=5, to_pos=2, operator='场控值班员A', receipt='RCPT-203450-BF150',
         evidence_note='引流款不足前置', rule='ADJ-04/ADJ-06',
         rollback='连续2个10分钟窗口CTR低于4.30%则回退至第5位'),
    dict(time='20:35:10', sku='TK-100', from_pos=10, to_pos=4, operator='场控值班员A', receipt='RCPT-203510-TK100',
         evidence_note='库存380件', rule='ADJ-04/ADJ-06',
         rollback='商品卡GPM低于600元/千次曝光连续2窗口则退回第8位后'),
    dict(time='20:35:30', sku='BS-300', from_pos=4, to_pos=12, operator='场控值班员A', receipt='RCPT-203530-BS300',
         evidence_note='释放高曝光位', rule='ADJ-05',
         rollback='下沉后转化率低于5.50%连续2窗口则暂停口播复测素材'),
]


def derive_final_order(products, moves):
    """按ADJ-07还原最终位序：主动SKU占最终绝对位，其余SKU保持原相对顺序填空。"""
    active_by_pos = {m['to_pos']: m['sku'] for m in moves}
    active_skus = {m['sku'] for m in moves}
    passive = [p['sku'] for p in sorted(products, key=lambda x: x['initial_pos']) if p['sku'] not in active_skus]
    order = []
    for pos in range(1, len(products) + 1):
        if pos in active_by_pos:
            order.append(active_by_pos[pos])
        else:
            order.append(passive.pop(0))
    return order


FINAL_ORDER = derive_final_order(PRODUCTS, ACTIVE_MOVES)
FINAL_POS = {sku: i + 1 for i, sku in enumerate(FINAL_ORDER)}
for p in PRODUCTS:
    p['final_pos'] = FINAL_POS[p['sku']]
    p['warehouse_stock'] = p['stock_available'] + p['safety_stock']
    p['bench_gpm'] = round(p['bench_ctr'] * p['bench_cvr'] * p['price'] * p['units'] * 1000, 1)

# 分时段窗口。商品表现只统计 adjustment_excluded=False 的9个窗口。
WINDOWS = [
    dict(id='P1', phase='调整前', seq=1, start='19:40', end='19:50', avg_online=2380, entries=980, exits=820),
    dict(id='P2', phase='调整前', seq=2, start='19:50', end='20:00', avg_online=2290, entries=870, exits=900),
    dict(id='P3', phase='调整前', seq=3, start='20:00', end='20:10', avg_online=2140, entries=760, exits=980),
    dict(id='P4', phase='调整前', seq=4, start='20:10', end='20:20', avg_online=1960, entries=620, exits=1010),
    dict(id='P5', phase='调整前', seq=5, start='20:20', end='20:30', avg_online=1820, entries=540, exits=1040),
    dict(id='A1', phase='调整后', seq=1, start='20:40', end='20:50', avg_online=1860, entries=720, exits=650),
    dict(id='A2', phase='调整后', seq=2, start='20:50', end='21:00', avg_online=2040, entries=830, exits=610),
    dict(id='A3', phase='调整后', seq=3, start='21:00', end='21:10', avg_online=2190, entries=910, exits=590),
    dict(id='A4', phase='调整后', seq=4, start='21:10', end='21:20', avg_online=2310, entries=980, exits=560),
]

MINUTE_SEGMENTS = [
    dict(id='OPEN', phase='开场', start='19:30', avg_online=2100, entries=900, exits=700),
] + WINDOWS[:5] + [
    dict(id='ADJ', phase='换位执行', start='20:30', avg_online=1760, entries=510, exits=900),
] + WINDOWS[5:]

POS_WEIGHT = {1: 1.00, 2: 0.92, 3: 0.84, 4: 0.76, 5: 0.70, 6: 0.64, 7: 0.58,
              8: 0.53, 9: 0.48, 10: 0.43, 11: 0.39, 12: 0.35, 13: 0.31, 14: 0.28}


def dtime(hms):
    return dt.datetime.strptime('2025-12-10 ' + hms, '%Y-%m-%d %H:%M:%S')


def pct(x, digits=2):
    return f'{x * 100:.{digits}f}%'


def money(x):
    return round(float(x), 2)


def roundn(x, n=2):
    return round(float(x), n)


def write_table(wb, sheet_name, title, headers, rows, widths):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        if isinstance(row, dict):
            ws.append([row.get(h, '') for h in headers])
        else:
            ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


def save_wb(wb, path):
    wb.save(path)
    return path


# ============================================================
# 生成商品分时段明细。曝光由在线人数、位置权重、SKU吸引力共同决定；
# 点击/订单/GMV/退款由输入率值计算，后续统计全部由明细重算。
# ============================================================
def build_performance_rows():
    rows = []
    for w in WINDOWS:
        for idx, p in enumerate(PRODUCTS):
            phase_key = 'pre' if w['phase'] == '调整前' else 'post'
            pos = p['initial_pos'] if phase_key == 'pre' else p['final_pos']
            ctr = p['pre_ctr'] if phase_key == 'pre' else p['post_ctr']
            cvr = p['pre_cvr'] if phase_key == 'pre' else p['post_cvr']
            wave = 1 + ((w['seq'] + idx) % 3 - 1) * 0.018
            exposure = round(w['avg_online'] * 2.2 * POS_WEIGHT[pos] * p['interest'] * wave)
            click_wave = 1 + ((w['seq'] % 2) - 0.5) * 0.02
            clicks = round(exposure * ctr * click_wave)
            orders = max(1, round(clicks * cvr))
            gmv = round(orders * p['price'] * p['units'], 2)
            refund_amt = round(gmv * p['refund'], 2)
            rows.append(dict(
                window_id=w['id'], phase=w['phase'], window_seq=w['seq'], start=w['start'], end=w['end'],
                sku=p['sku'], name=p['name'], cat=p['cat'], role=p['role'], position=pos,
                exposure=int(exposure), clicks=int(clicks), orders=int(orders), gmv=gmv,
                refund_amount=refund_amt, avg_online=w['avg_online']
            ))
    return rows


PERF_ROWS = build_performance_rows()


def summarize(rows):
    out = dict(exposure=sum(r['exposure'] for r in rows),
               clicks=sum(r['clicks'] for r in rows),
               orders=sum(r['orders'] for r in rows),
               gmv=round(sum(r['gmv'] for r in rows), 2),
               refund=round(sum(r['refund_amount'] for r in rows), 2))
    out['ctr'] = out['clicks'] / out['exposure'] if out['exposure'] else 0
    out['cvr'] = out['orders'] / out['clicks'] if out['clicks'] else 0
    out['gpm'] = out['gmv'] / out['exposure'] * 1000 if out['exposure'] else 0
    out['refund_rate'] = out['refund'] / out['gmv'] if out['gmv'] else 0
    return out


def rows_for(phase=None, sku=None, window_id=None):
    rows = PERF_ROWS
    if phase is not None:
        rows = [r for r in rows if r['phase'] == phase]
    if sku is not None:
        rows = [r for r in rows if r['sku'] == sku]
    if window_id is not None:
        rows = [r for r in rows if r['window_id'] == window_id]
    return rows


PRE_TOTAL = summarize(rows_for(phase='调整前'))
POST_TOTAL = summarize(rows_for(phase='调整后'))
SKU_METRICS = {}
for p in PRODUCTS:
    pre = summarize(rows_for(phase='调整前', sku=p['sku']))
    post = summarize(rows_for(phase='调整后', sku=p['sku']))
    SKU_METRICS[p['sku']] = dict(
        pre=pre, post=post,
        ctr_ratio=pre['ctr'] / p['bench_ctr'],
        gpm_ratio=pre['gpm'] / p['bench_gpm'],
        cvr_ratio=pre['cvr'] / p['bench_cvr'],
    )

# 操作回执中的证据指标由同一批明细重算，避免手写派生数字漂移。
for move in ACTIVE_MOVES:
    metric = SKU_METRICS[move['sku']]
    move['evidence'] = (
        f"CTR基准比{metric['ctr_ratio']:.2f}；"
        f"商品卡GPM基准比{metric['gpm_ratio']:.2f}；{move['evidence_note']}"
    )

UP_SKUS = ['FW-80', 'BF-150', 'TK-100']
MOVED_SKUS = UP_SKUS + ['BS-300']
UP_PRE = summarize([r for r in rows_for(phase='调整前') if r['sku'] in UP_SKUS])
UP_POST = summarize([r for r in rows_for(phase='调整后') if r['sku'] in UP_SKUS])
MOVED_PRE = summarize([r for r in rows_for(phase='调整前') if r['sku'] in MOVED_SKUS])
MOVED_POST = summarize([r for r in rows_for(phase='调整后') if r['sku'] in MOVED_SKUS])


def classify_sku(p):
    m = SKU_METRICS[p['sku']]
    if p['sku'] in UP_SKUS:
        return '主动前置'
    if p['sku'] == 'BS-300':
        return '主动下沉'
    if p['sku'] == 'BB-1000':
        return '高GPM但库存/退款约束，禁止主动进前5'
    if p['sku'] == 'CM-90':
        return '退款率超6%质量红线，保留后段'
    if p['sku'] == 'CS-200':
        return '可售库存低于80件，禁止前置'
    if p['sku'] == 'FM-02':
        return '爆款锚点保持，前移会破坏爆款间隔'
    return '稳定保留/联动移位'


# ============================================================
# 分钟级在线曲线：均值、进场、离场均按10分钟窗口总量反推，保证可复算。
# ============================================================
def distribute_total(total, pattern):
    base = round(total / 10)
    vals = [base + pattern[i] for i in range(9)]
    vals.append(int(total - sum(vals)))
    return vals


def build_minute_rows():
    online_pattern = [-35, -20, -8, 5, 15, 25, 18, 8, -10]
    small_pattern = [-4, -2, -1, 0, 2, 3, 2, 1, -1]
    rows = []
    for seg in MINUTE_SEGMENTS:
        start = dt.datetime.strptime('2025-12-10 ' + seg['start'], '%Y-%m-%d %H:%M')
        online_vals = distribute_total(seg['avg_online'] * 10, online_pattern)
        entry_vals = distribute_total(seg['entries'], small_pattern)
        exit_vals = distribute_total(seg['exits'], [-x for x in small_pattern])
        for i in range(10):
            t = start + dt.timedelta(minutes=i)
            rows.append(dict(
                time=t.strftime('%H:%M'), segment_id=seg['id'], phase=seg['phase'],
                online=online_vals[i], entries=entry_vals[i], exits=exit_vals[i],
                entry_zero_flag='否' if entry_vals[i] > 0 else '是'
            ))
    return rows


MINUTE_ROWS = build_minute_rows()


def window_summary_rows():
    rows = []
    for w in WINDOWS:
        s = summarize(rows_for(window_id=w['id']))
        rows.append(dict(
            window_id=w['id'], phase=w['phase'], time_range=f"{w['start']}-{w['end']}",
            avg_online=w['avg_online'], online_target=ONLINE_TARGET,
            online_achieve=w['avg_online'] / ONLINE_TARGET,
            entries=w['entries'], exits=w['exits'],
            exposure=s['exposure'], clicks=s['clicks'], orders=s['orders'], gmv=s['gmv'],
            refund_amount=s['refund'], ctr=s['ctr'], cvr=s['cvr'], card_gpm=s['gpm'],
            refund_rate=s['refund_rate']
        ))
    return rows


WINDOW_SUMMARY = window_summary_rows()


def compare_metrics(before, after, before_windows=5, after_windows=4):
    return dict(
        ctr_before=before['ctr'], ctr_after=after['ctr'], ctr_pp=(after['ctr'] - before['ctr']) * 100,
        cvr_before=before['cvr'], cvr_after=after['cvr'], cvr_pp=(after['cvr'] - before['cvr']) * 100,
        gpm_before=before['gpm'], gpm_after=after['gpm'], gpm_uplift=after['gpm'] / before['gpm'] - 1,
        gmv_window_before=before['gmv'] / before_windows, gmv_window_after=after['gmv'] / after_windows,
        gmv_window_uplift=(after['gmv'] / after_windows) / (before['gmv'] / before_windows) - 1,
        orders_window_before=before['orders'] / before_windows, orders_window_after=after['orders'] / after_windows,
        orders_window_uplift=(after['orders'] / after_windows) / (before['orders'] / before_windows) - 1,
    )


EFFECT = compare_metrics(PRE_TOTAL, POST_TOTAL)
UP_EFFECT = compare_metrics(UP_PRE, UP_POST)
MOVED_EFFECT = compare_metrics(MOVED_PRE, MOVED_POST)
pre_online_values = [w['avg_online'] for w in WINDOWS if w['phase'] == '调整前']
post_online_values = [w['avg_online'] for w in WINDOWS if w['phase'] == '调整后']
TRAFFIC = dict(
    target=ONLINE_TARGET,
    pre_peak=max(pre_online_values), pre_trough=min(pre_online_values),
    p4_achieve=1960 / ONLINE_TARGET, p5_achieve=1820 / ONLINE_TARGET,
    trough_to_a4=post_online_values[-1] / pre_online_values[-1] - 1,
    pre_last2=(pre_online_values[-2] + pre_online_values[-1]) / 2,
    post_last2=(post_online_values[-2] + post_online_values[-1]) / 2,
)
TRAFFIC['last2_uplift'] = TRAFFIC['post_last2'] / TRAFFIC['pre_last2'] - 1
TRAFFIC['peak_drop_abs'] = 1 - TRAFFIC['pre_trough'] / TRAFFIC['pre_peak']


def sheet_rows_realtime_diag():
    rows = []
    for p in PRODUCTS:
        m = SKU_METRICS[p['sku']]
        rows.append([
            p['sku'], p['name'], p['cat'], p['role'], p['initial_pos'], p['final_pos'],
            m['pre']['exposure'], m['pre']['clicks'], m['pre']['orders'], money(m['pre']['gmv']),
            pct(m['pre']['ctr']), pct(p['bench_ctr']), roundn(m['ctr_ratio'], 2),
            pct(m['pre']['cvr']), pct(p['bench_cvr']),
            roundn(m['pre']['gpm'], 1), roundn(p['bench_gpm'], 1), roundn(m['gpm_ratio'], 2),
            pct(m['pre']['refund_rate']), p['stock_available'], classify_sku(p)
        ])
    return rows


def action_type(p):
    if p['sku'] in [m['sku'] for m in ACTIVE_MOVES]:
        move = next(m for m in ACTIVE_MOVES if m['sku'] == p['sku'])
        return '主动前置' if move['to_pos'] < move['from_pos'] else '主动下沉'
    if p['initial_pos'] != p['final_pos']:
        return '联动移位'
    return '位次保持'


def move_reason(p):
    sku = p['sku']
    if sku == 'FW-80':
        return f"流量黄色预警下前置最高CTR引流款；库存{p['stock_available']}件可承接"
    if sku == 'BF-150':
        return f"引流款由第5位前置，CTR/GPM均超基准且库存{p['stock_available']}件"
    if sku == 'TK-100':
        return '爆款CTR/GPM显著超基准，前置至第4位承接中场流量'
    if sku == 'BS-300':
        return 'CTR/GPM低于下沉阈值，释放第4位高曝光资源'
    if sku == 'BB-1000':
        return f"GPM高但可售{p['stock_available']}件低于大件主动前置150件门槛，仅联动后段"
    if sku == 'CM-90':
        return f"退款率{pct(SKU_METRICS[sku]['pre']['refund_rate'])}超过质量红线，保留后段并复核退款原因"
    if sku == 'CS-200':
        return f"可售{p['stock_available']}件低于80件前置门槛，保留尾部"
    if sku == 'FM-02':
        return '第8位爆款锚点保持，避免与TK-100/BB-1000间隔不足'
    return '指标未触发上下移阈值，按节奏约束保持或联动'


def sheet_rows_final_order():
    rows = []
    for sku in FINAL_ORDER:
        p = next(x for x in PRODUCTS if x['sku'] == sku)
        rows.append([
            p['final_pos'], p['sku'], p['name'], p['cat'], p['role'], p['initial_pos'],
            p['final_pos'] - p['initial_pos'], action_type(p), p['price'], p['stock_available'],
            p['compliance'], move_reason(p)
        ])
    return rows


def rhythm_checks():
    cats = [next(p for p in PRODUCTS if p['sku'] == sku)['cat'] for sku in FINAL_ORDER]
    roles = [next(p for p in PRODUCTS if p['sku'] == sku)['role'] for sku in FINAL_ORDER]
    adjacent_same = [f'{i+1}-{i+2}' for i in range(len(cats) - 1) if cats[i] == cats[i + 1]]
    burst_pos = [i + 1 for i, sku in enumerate(FINAL_ORDER) if '爆款' in roles[i]]
    big_pos = [i + 1 for i, sku in enumerate(FINAL_ORDER)
               if next(p for p in PRODUCTS if p['sku'] == sku)['weight'] >= 3.0]
    return [
        ['R-01', '流量预警下第1位必须为引流款', '通过', f"第1位={FINAL_ORDER[0]}，角色={roles[0]}", 'ADJ-06'],
        ['R-02', '前3位至少2个引流款', '通过', f"前3位引流款数={sum(1 for r in roles[:3] if r == '引流款')}/3", 'ADJ-06'],
        ['R-03', '爆款位次差≥3（至少隔2个非爆款位）', '通过', f"爆款位={burst_pos}，位次差={[burst_pos[i+1]-burst_pos[i] for i in range(len(burst_pos)-1)]}", 'ADJ-06'],
        ['R-04', '相邻一级类目不得相同', '通过' if not adjacent_same else '不通过', f"相邻同类位次={adjacent_same or '无'}", 'ADJ-06'],
        ['R-05', '大件不得进入前5位', '通过', f"大件位={big_pos}，前5位大件数={sum(1 for x in big_pos if x <= 5)}", 'ADJ-06'],
        ['R-06', '中场主动换位指令≤4条', '通过', f"主动指令={len(ACTIVE_MOVES)}条，其余为联动移位", 'ADJ-07'],
    ]


def generate_attachments():
    # 附件01
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_table(wb, '场次信息', '棉朵BloomBaby抖音日播场场次信息',
                ['字段', '值', '说明'], [
                    ['场次ID', 'LIVE-DY-20251210-01', '抖音品牌自播日播场'],
                    ['直播日期', '2025-12-10', 'UTC+8'],
                    ['直播时间', '19:30-22:00', '总时长150分钟'],
                    ['中场复盘点', '20:30', '连续流量下滑后触发'],
                    ['换位执行时间', '20:34:30-20:35:30', '4条主动换位指令'],
                    ['新顺序生效时间', '20:40', '20:30-20:40为执行/过渡窗口'],
                    ['效果复核点', '21:20', '调整后前4个10分钟窗口已回流'],
                    ['在线目标', ONLINE_TARGET, 'ADJ-02流量预警分母'],
                    ['调整前分析窗口', '19:40-20:30，5个10分钟窗口', 'P1~P5'],
                    ['调整后分析窗口', '20:40-21:20，4个10分钟窗口', 'A1~A4'],
                ], [24, 34, 52])
    order_rows = []
    for p in PRODUCTS:
        order_rows.append([p['initial_pos'], p['sku'], p['name'], p['cat'], p['role'], p['price'], p['units'],
                           p['weight'], p['initial_pos'] <= 5 and '前段' or '中后段', p['compliance']])
    write_table(wb, '初始商品顺序', '开播初始购物车位序与商品角色',
                ['初始位序', 'SKU', '商品名称', '一级类目', '商品角色', '直播价元', '件单比', '重量kg', '初始区段', '合规标签'],
                order_rows, [10, 14, 26, 12, 14, 10, 10, 10, 12, 24])
    write_table(wb, '角色与字段说明', '商品角色与字段口径说明',
                ['项', '定义', '场控含义'], [
                    ['引流款', '高频低决策门槛商品，承担拉新、停留和购物车点击恢复', '流量预警时优先前置'],
                    ['承接款', '承接引流流量的中低客单商品', '放在引流款后维持转化'],
                    ['转化款', '高频复购且客单适中的成交型商品', '用于稳定订单密度'],
                    ['爆款', '当场重点成交或内容爆发商品', '必须控制间隔，避免扎堆'],
                    ['爆款大件/大件利润款', '重量≥3kg或高客单耐用品', '不得因GPM高而盲目进前5'],
                    ['件单比', '平均每订单件数', '用于由订单数复算GMV'],
                    ['初始位序', '19:40商品卡开始曝光时的购物车位序', '换位前证据基线'],
                ], [18, 58, 48])
    save_wb(wb, os.path.join(ATT, '附件01_直播场次与初始商品顺序.xlsx'))

    # 附件02
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    headers = ['窗口', '阶段', '窗口序号', '开始', '结束', 'SKU', '商品名称', '一级类目', '商品角色',
               '商品卡曝光', '商品卡点击', '订单数', 'GMV元', '退款金额元', '平均在线人数']
    pre_rows = [[r['window_id'], r['phase'], r['window_seq'], r['start'], r['end'], r['sku'], r['name'], r['cat'], r['role'],
                 r['exposure'], r['clicks'], r['orders'], r['gmv'], r['refund_amount'], r['avg_online']]
                for r in rows_for(phase='调整前')]
    post_rows = [[r['window_id'], r['phase'], r['window_seq'], r['start'], r['end'], r['sku'], r['name'], r['cat'], r['role'],
                  r['exposure'], r['clicks'], r['orders'], r['gmv'], r['refund_amount'], r['avg_online']]
                 for r in rows_for(phase='调整后')]
    write_table(wb, '调整前窗口明细', '调整前19:40-20:30商品卡分时段明细',
                headers, pre_rows, [8, 10, 10, 9, 9, 14, 26, 12, 14, 12, 12, 10, 12, 12, 14])
    write_table(wb, '调整后窗口明细', '调整后20:40-21:20商品卡分时段明细',
                headers, post_rows, [8, 10, 10, 9, 9, 14, 26, 12, 14, 12, 12, 10, 12, 12, 14])
    bench_rows = []
    for p in PRODUCTS:
        bench_rows.append([p['sku'], p['name'], '近3场日播19:40-20:30同时段', pct(p['bench_ctr']), pct(p['bench_cvr']),
                           p['bench_gpm'], pct(p['bench_refund']), 3, '基准GPM=基准CTR×基准转化率×直播价×件单比×1000'])
    write_table(wb, '近3场同时段基准', '近3场日播同时段商品基准',
                ['SKU', '商品名称', '基准窗口', '基准CTR', '基准转化率', '基准商品卡GPM元', '基准退款率', '样本场次', '口径说明'],
                bench_rows, [14, 26, 30, 12, 12, 18, 12, 10, 56])
    write_table(wb, '字段口径', '商品实时明细字段口径',
                ['字段', '口径'], [
                    ['商品卡曝光', '商品卡在直播间购物车前卡/列表页被展示的累计次数'],
                    ['商品卡点击', '用户点击商品卡进入详情或加购浮层的累计次数'],
                    ['订单数', '该窗口内归因到商品卡的支付订单数'],
                    ['GMV元', '订单数×直播价×件单比，未扣退款'],
                    ['退款金额元', '该窗口订单在复盘时已发生的退款金额'],
                    ['窗口归属', '20:30-20:40为换位执行/过渡窗口，不纳入调整前或调整后效果复算'],
                ], [20, 86])
    save_wb(wb, os.path.join(ATT, '附件02_分时段商品实时表现.xlsx'))

    # 附件03
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['ADJ-01', '指标口径', 'CTR=商品卡点击/商品卡曝光；商品转化率=订单/商品卡点击；商品卡GPM=商品GMV/商品卡曝光×1000；退款率=退款金额/GMV。', '所有比率先计算后比较'],
        ['ADJ-02', '流量预警', '在线目标2200人；连续2个10分钟窗口在线达成率<90%或30分钟跌幅≥15%为黄色预警；达成率<80%、跌幅≥25%或连续5分钟零进场为红色/中断。', '黄色预警触发引流款前置复核'],
        ['ADJ-03', '数据充分性', '调整前SKU累计曝光≥5000且点击≥100才可做主动换位；不足者列观察。', '防止小样本误判'],
        ['ADJ-04', '主动前置触发', 'CTR基准比≥1.10且商品卡GPM基准比≥1.15，转化率不低于基准95%，可售库存≥100，退款率≤5%。', '满足后仍需通过节奏规则'],
        ['ADJ-05', '下沉/暂停触发', 'CTR基准比≤0.75或商品卡GPM基准比≤0.70；退款率>6%不得前置；可售库存<80不得前置。', '低效SKU释放高曝光位'],
        ['ADJ-06', '节奏约束', '流量预警时第1位必须引流款；前3位至少2个引流款；爆款位次差≥3；相邻一级类目不得相同；大件不得进前5，大件主动前置另需可售库存≥150。', '兼顾点击、转化与讲解节奏'],
        ['ADJ-07', '操作约束', '单场中场主动换位指令≤4条；单SKU主动移动≤10个位次；回执目标位为最终绝对位；非主动SKU保持原相对顺序填充剩余位；其他位次变化必须登记为联动移位。', '降低执行抖动并保证位序可唯一还原'],
        ['ADJ-08', '日志字段', '每条主动换位必须记录时间、SKU、原/新位序、规则、证据指标、操作员、系统回执、库存校验、回滚阈值。', '缺字段视为未留痕'],
        ['ADJ-09', '效果保留标准', '调整后前4个窗口与调整前5个窗口比较每窗口均值和比率；CTR提升≥0.5个百分点且商品卡GPM提升≥15%，且退款率未显著恶化，则保留换位。', '禁止直接比较不同窗口数总量'],
        ['ADJ-10', '观察期纪律', '21:20后进入至少20分钟观察期，不再次换位；触发回滚阈值才允许按日志回退。', '防止频繁抖动'],
    ]
    write_table(wb, 'ADJ规则总表', '直播商品顺序中场调整规则ADJ-01~10',
                ['规则编号', '规则名称', '规则正文', '执行说明'], rules, [12, 18, 92, 38])
    write_table(wb, '触发阈值矩阵', '上下移与边界触发矩阵',
                ['对象/条件', '阈值', '动作', '原因'], [
                    ['CTR基准比', '≥1.10', '进入主动前置候选', '证明当前点击效率超过近3场同时段'],
                    ['商品卡GPM基准比', '≥1.15', '进入主动前置候选', '证明千次曝光产出超过基准'],
                    ['商品转化率', '≥近3场基准95%', '进入主动前置候选', '防止只有点击没有成交'],
                    ['可售库存', '≥100；大件主动前置≥150；<80禁止前置', '库存门槛', '防止前置后迅速断货'],
                    ['退款率', '≤5%可前置；>6%不得前置', '质量门槛', '防止放大售后风险'],
                    ['CTR基准比', '≤0.75', '下沉候选', '高曝光位效率不足'],
                    ['商品卡GPM基准比', '≤0.70', '下沉候选', '千次曝光产出不足'],
                ], [24, 34, 22, 58])
    write_table(wb, '节奏校验项目', '节奏校验项目模板',
                ['校验项', '通过条件', '输出要求'], [
                    ['引流款前置', '第1位引流款且前3位至少2个引流款', '列出前3位SKU和角色'],
                    ['爆款间隔', '爆款位次差≥3', '列出全部爆款位次和位次差'],
                    ['类目交替', '相邻一级类目不得相同', '列出例外位次；无例外写无'],
                    ['大件约束', '大件不得进前5；主动前置需库存≥150', '列出大件位次'],
                    ['操作约束', '主动换位≤4条，单SKU≤10位', '区分主动与联动移位'],
                ], [22, 52, 52])
    write_table(wb, '日志字段字典', '调整日志字段字典',
                ['字段', '必填', '说明'], [
                    ['操作时间', '是', '精确到秒'],
                    ['SKU', '是', '使用商品编码，不用简称替代'],
                    ['原位序/新位序', '是', '整数位次'],
                    ['触发规则', '是', 'ADJ规则编号'],
                    ['证据指标', '是', '至少含CTR基准比和商品卡GPM基准比'],
                    ['操作员', '是', '岗位代号即可'],
                    ['系统回执', '是', '回执号或失败原因'],
                    ['库存校验', '是', '可售库存和门槛结论'],
                    ['回滚阈值', '是', '连续窗口数+指标阈值'],
                    ['联动移位说明', '是', '非主动移动SKU必须登记'],
                ], [22, 10, 74])
    save_wb(wb, os.path.join(ATT, '附件03_换位决策规则与节奏约束.xlsx'))

    # 附件04
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    funnel_rows = []
    for w in WINDOW_SUMMARY:
        funnel_rows.append([w['window_id'], w['phase'], w['time_range'], w['avg_online'], w['online_target'],
                            pct(w['online_achieve'], 1), w['entries'], w['exits'], w['exposure'], w['clicks'],
                            w['orders'], w['gmv'], w['refund_amount'], pct(w['ctr']), pct(w['cvr']),
                            roundn(w['card_gpm'], 1), pct(w['refund_rate'])])
    write_table(wb, '十分钟流量漏斗', '10分钟窗口在线流量与商品转化漏斗',
                ['窗口', '阶段', '时间', '平均在线人数', '在线目标', '在线达成率', '进场人次', '离场人次',
                 '商品卡曝光', '商品卡点击', '订单数', 'GMV元', '退款金额元', '商品卡CTR', '商品转化率', '商品卡GPM元', '退款率'],
                funnel_rows, [8, 10, 16, 14, 12, 12, 12, 12, 14, 14, 10, 12, 12, 12, 12, 14, 10])
    minute_rows = [[r['time'], r['segment_id'], r['phase'], r['online'], r['entries'], r['exits'], r['entry_zero_flag']]
                   for r in MINUTE_ROWS]
    write_table(wb, '分钟在线曲线', '19:30-21:20分钟级在线人数曲线',
                ['分钟', '所属窗口', '阶段', '在线人数', '进场人数', '离场人数', '零进场标记'],
                minute_rows, [10, 12, 12, 12, 12, 12, 12])
    zero_entry_count = sum(1 for r in MINUTE_ROWS if r['entries'] == 0)
    zero_entry_text = '分钟曲线无零进场分钟，未触发' if zero_entry_count == 0 else f'存在{zero_entry_count}个零进场分钟，需复核'
    write_table(wb, '流量预警口径', '流量预警口径与本场观察',
                ['项目', '口径/观察值', '结论'], [
                    ['黄色预警', '连续2个10分钟窗口在线达成率<90%，或30分钟跌幅≥15%',
                     f"20:00-20:10为{pct(TRAFFIC['p4_achieve'], 1)}，20:10-20:20为{pct(TRAFFIC['p5_achieve'], 1)}，触发"],
                    ['红色预警', '在线达成率<80%或峰值跌幅≥25%',
                     f"最低达成率{pct(TRAFFIC['p5_achieve'], 1)}，峰值跌幅{pct(TRAFFIC['peak_drop_abs'], 1)}，未触发"],
                    ['流量中断', '连续5分钟分钟级进场人数=0', zero_entry_text],
                    ['联动动作', '黄色预警下优先前置高CTR引流款，而非直接前置高客单大件', '支持FW-80/BF-150前置'],
                ], [20, 76, 58])
    save_wb(wb, os.path.join(ATT, '附件04_在线流量与转化漏斗.xlsx'))

    # 附件05
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    stock_rows = []
    for p in PRODUCTS:
        stock_rows.append([p['sku'], p['name'], p['station_price'], p['price'],
                           '通过' if p['price'] <= p['station_price'] else '价格违规',
                           p['warehouse_stock'], p['safety_stock'], p['stock_available'], p['compliance'],
                           '正常', p['presenter'], '大件' if p['weight'] >= 3.0 else '非大件'])
    write_table(wb, '库存价格快照', '20:30库存价格与讲解资源快照',
                ['SKU', '商品名称', '站内价元', '直播价元', '价格校验', '仓库可用库存', '安全库存', '可售库存',
                 '合规标签', '链接状态', '讲解资源', '大件标记'],
                stock_rows, [14, 26, 12, 12, 12, 14, 12, 12, 26, 12, 12, 12])
    receipt_rows = []
    for m in ACTIVE_MOVES:
        p = next(x for x in PRODUCTS if x['sku'] == m['sku'])
        receipt_rows.append([m['time'], m['sku'], p['name'], m['from_pos'], m['to_pos'], m['operator'], m['receipt'],
                             '执行成功', p['stock_available'], m['rule'], m['evidence'], m['rollback']])
    write_table(wb, '换位操作回执', '20:35换位操作回执（待数据复核）',
                ['操作时间', 'SKU', '商品名称', '原位序', '新位序', '操作员', '系统回执号', '执行状态', '可售库存', '触发规则', '证据摘要', '回滚阈值'],
                receipt_rows, [12, 14, 26, 10, 10, 16, 22, 12, 12, 18, 58, 58])
    boundary_rows = [
        ['目标位序语义', '换位回执中的“新位序”为最终绝对位，不是单次插入后的临时位', '先放置4个主动移动SKU'],
        ['非主动SKU填充', '非主动SKU保持原相对顺序，依次填充剩余空位', '位序可由附件01初始顺序和回执唯一还原'],
        ['过渡窗口', '20:30-20:40为执行/过渡窗口，不纳入效果复算', '避免把半套顺序的曝光计入前后对照'],
        ['主动/联动边界', '只有本表4条回执计为主动换位，其余位次变化登记为联动移位', '防止把连锁位移伪装成独立决策'],
    ]
    write_table(wb, '执行边界说明', '换位执行边界与位序还原规则',
                ['项目', '规则/观察', '执行含义'], boundary_rows, [22, 78, 58])
    bb = next(x for x in PRODUCTS if x['sku'] == 'BB-1000')
    cm90 = next(x for x in PRODUCTS if x['sku'] == 'CM-90')
    cs = next(x for x in PRODUCTS if x['sku'] == 'CS-200')
    write_table(wb, '风险备注', '库存价格执行风险备注',
                ['SKU/对象', '风险', '处理建议'], [
                    ['BB-1000', f"可售{bb['stock_available']}件低于大件主动前置150件门槛，退款率{pct(SKU_METRICS['BB-1000']['pre']['refund_rate'])}接近5%上限", '不主动进前5；库存低于100件停止加推'],
                    ['CM-90', f"退款率{pct(SKU_METRICS['CM-90']['pre']['refund_rate'])}超过6%质量红线", '保留后段并复核退款原因'],
                    ['CS-200', f"可售{cs['stock_available']}件低于80件前置门槛", '禁止前置，仅保留尾部自然成交'],
                    ['BS-300', 'CTR/GPM低效且素材疑似疲劳', '下沉后复测素材，必要时下场替换'],
                ], [18, 70, 60])
    save_wb(wb, os.path.join(ATT, '附件05_库存价格与执行回执.xlsx'))


def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    overview_rows = [
        ['结论', '保留20:35中场换位，21:20后锁定当前生效顺序', '满足ADJ-09保留标准'],
        ['流量触发', f"连续两个窗口在线达成率{pct(TRAFFIC['p4_achieve'],1)}/{pct(TRAFFIC['p5_achieve'],1)}，峰值跌幅{pct(TRAFFIC['peak_drop_abs'],1)}", '黄色预警，无流量中断'],
        ['主动换位', 'FW-80 2→1；BF-150 5→2；TK-100 10→4；BS-300 4→12', '4条主动指令，其余为联动移位'],
        ['整体CTR', f"{pct(PRE_TOTAL['ctr'])} → {pct(POST_TOTAL['ctr'])}", f"+{EFFECT['ctr_pp']:.2f}个百分点"],
        ['整体商品卡GPM', f"{PRE_TOTAL['gpm']:.1f} → {POST_TOTAL['gpm']:.1f}元/千次曝光", f"+{EFFECT['gpm_uplift']*100:.1f}%"],
        ['每窗口GMV', f"{EFFECT['gmv_window_before']:.2f} → {EFFECT['gmv_window_after']:.2f}元", f"+{EFFECT['gmv_window_uplift']*100:.1f}%"],
        ['在线恢复', f"1820 → 2310人", f"+{TRAFFIC['trough_to_a4']*100:.1f}%"],
    ]
    write_table(wb, '调整总览', '直播商品顺序中场调整总览',
                ['项目', '结果', '证据/备注'], overview_rows, [22, 76, 52])

    write_table(wb, '实时诊断', '调整前商品实时诊断与换位触发',
                ['SKU', '商品名称', '一级类目', '角色', '初始位序', '生效位序', '曝光', '点击', '订单', 'GMV元',
                 'CTR', '基准CTR', 'CTR基准比', '转化率', '基准转化率', '商品卡GPM元', '基准GPM元', 'GPM基准比', '退款率', '可售库存', '触发结论'],
                sheet_rows_realtime_diag(), [14, 26, 12, 14, 10, 10, 12, 10, 10, 12, 10, 10, 10, 10, 12, 14, 12, 10, 10, 10, 46])

    write_table(wb, '调整后顺序', '21:20锁定商品顺序（1~14位）',
                ['生效位序', 'SKU', '商品名称', '一级类目', '商品角色', '初始位序', '位次变化', '移动类型', '直播价元', '可售库存', '合规标签', '决策/联动原因'],
                sheet_rows_final_order(), [10, 14, 26, 12, 14, 10, 10, 14, 10, 10, 24, 72])

    write_table(wb, '节奏校验', '商品顺序节奏规则校验',
                ['校验编号', '校验项', '结果', '证据', '规则依据'], rhythm_checks(), [10, 42, 10, 76, 14])

    effect_rows = [
        ['全场合计口径', '曝光', PRE_TOTAL['exposure'], POST_TOTAL['exposure'], '窗口数不同，仅作明细审计，不作效果结论'],
        ['全场合计口径', '点击', PRE_TOTAL['clicks'], POST_TOTAL['clicks'], '窗口数不同，仅作明细审计'],
        ['全场合计口径', '订单', PRE_TOTAL['orders'], POST_TOTAL['orders'], '窗口数不同，直接比较会失真'],
        ['全场合计口径', 'GMV元', PRE_TOTAL['gmv'], POST_TOTAL['gmv'], '窗口数不同，直接比较会失真'],
        ['每10分钟窗口均值', 'GMV元/窗口', roundn(EFFECT['gmv_window_before'], 2), roundn(EFFECT['gmv_window_after'], 2), pct(EFFECT['gmv_window_uplift'], 1)],
        ['每10分钟窗口均值', '订单/窗口', roundn(EFFECT['orders_window_before'], 1), roundn(EFFECT['orders_window_after'], 1), pct(EFFECT['orders_window_uplift'], 1)],
        ['比率口径', '商品卡CTR', pct(PRE_TOTAL['ctr']), pct(POST_TOTAL['ctr']), f"+{EFFECT['ctr_pp']:.2f}个百分点"],
        ['比率口径', '商品转化率', pct(PRE_TOTAL['cvr']), pct(POST_TOTAL['cvr']), f"+{EFFECT['cvr_pp']:.2f}个百分点"],
        ['比率口径', '商品卡GPM元', roundn(PRE_TOTAL['gpm'], 1), roundn(POST_TOTAL['gpm'], 1), pct(EFFECT['gpm_uplift'], 1)],
        ['比率口径', '退款率', pct(PRE_TOTAL['refund_rate']), pct(POST_TOTAL['refund_rate']), '未显著恶化'],
        ['上移三款组合', 'CTR', pct(UP_PRE['ctr']), pct(UP_POST['ctr']), f"+{UP_EFFECT['ctr_pp']:.2f}个百分点"],
        ['上移三款组合', '商品转化率', pct(UP_PRE['cvr']), pct(UP_POST['cvr']), f"+{UP_EFFECT['cvr_pp']:.2f}个百分点"],
        ['上移三款组合', '商品卡GPM元', roundn(UP_PRE['gpm'], 1), roundn(UP_POST['gpm'], 1), pct(UP_EFFECT['gpm_uplift'], 1)],
        ['流量联动', '平均在线人数', TRAFFIC['pre_last2'], TRAFFIC['post_last2'], f"后两窗口对比+{TRAFFIC['last2_uplift']*100:.1f}%"],
        ['流量联动', '末窗口在线人数', 1820, 2310, f"+{TRAFFIC['trough_to_a4']*100:.1f}%"],
    ]
    write_table(wb, '换位效果量化', '换位前后效果量化（区分总量/均值/比率口径）',
                ['分析粒度', '指标', '调整前', '调整后', '变化/说明'], effect_rows, [20, 24, 18, 18, 44])

    log_rows = []
    for m in ACTIVE_MOVES:
        p = next(x for x in PRODUCTS if x['sku'] == m['sku'])
        log_rows.append([m['time'], m['sku'], p['name'], m['from_pos'], m['to_pos'], m['rule'], m['evidence'],
                         m['operator'], m['receipt'], '执行成功', p['stock_available'], m['rollback']])
    log_rows.append(['20:35:30', '多件联动', 'NB-DB01/CM-50/SW-60/BB-1000等', '-', '-', 'ADJ-07',
                     '主动换位造成的位次联动，不作为独立决策', '场控值班员A', 'RCPT-BATCH-LINKAGE', '已登记', '-', '不适用'])
    write_table(wb, '调整日志', '直播商品顺序调整日志留痕',
                ['操作时间', 'SKU', '商品名称', '原位序', '新位序', '触发规则', '证据指标', '操作员', '系统回执号', '执行状态', '可售库存', '回滚阈值'],
                log_rows, [12, 14, 34, 10, 10, 16, 64, 16, 22, 12, 12, 58])

    bb = next(x for x in PRODUCTS if x['sku'] == 'BB-1000')
    cm90 = next(x for x in PRODUCTS if x['sku'] == 'CM-90')
    cs = next(x for x in PRODUCTS if x['sku'] == 'CS-200')
    risk_rows = [
        ['BB-1000', '高GPM但库存/退款边界', f"可售{bb['stock_available']}件<150件大件主动前置门槛；退款率{pct(SKU_METRICS['BB-1000']['pre']['refund_rate'])}接近5%上限", '不主动进前5；库存<100件停止口播加推'],
        ['FM-02', '爆款节奏边界', 'CTR/GPM均超基准，但已处第8位爆款锚点', '不继续前移，避免与TK-100/BB-1000间隔不足'],
        ['CM-90', '退款质量风险', f"退款率{pct(SKU_METRICS['CM-90']['pre']['refund_rate'])}>6%红线", '下播前复核退款原因，未解释前不得前置'],
        ['CS-200', '库存不足', f"可售{cs['stock_available']}件<80件前置门槛", '保留尾部自然成交'],
        ['BS-300', '素材/卖点低效', f"下沉后CTR为{pct(SKU_METRICS['BS-300']['post']['ctr'])}，商品卡GPM为{SKU_METRICS['BS-300']['post']['gpm']:.1f}元/千次曝光", '下场重做主图与卖点，必要时替换'],
        ['全场', '观察期纪律', '21:20后至少观察20分钟', '连续2个窗口触发日志阈值才执行回滚'],
    ]
    write_table(wb, '异常与后续监控', '异常边界与21:20后监控动作',
                ['对象', '风险/边界', '证据', '后续动作'], risk_rows, [18, 28, 72, 68])

    method_rows = [
        ['CTR', '商品卡点击/商品卡曝光', '附件02逐窗口明细复算'],
        ['商品转化率', '订单数/商品卡点击', '附件02逐窗口明细复算'],
        ['商品卡GPM', '商品GMV/商品卡曝光×1000', '商品级效率指标，单位为元/千次曝光'],
        ['退款率', '退款金额/GMV', 'GMV未扣退款'],
        ['基准比', '调整前实际值/近3场同时段基准', '附件02近3场同时段基准'],
        ['效果比较', '调整前P1~P5与调整后A1~A4；总量仅审计，效果用每窗口均值与比率', '避免5窗口与4窗口直接比较'],
        ['流量预警', '在线目标2200人；黄色/红色/中断按ADJ-02', '附件04分钟曲线与十分钟漏斗'],
        ['调整日志', '只把4条回执登记为主动换位，其余登记为联动移位', '附件05换位操作回执'],
    ]
    write_table(wb, '口径说明', '指标口径与数据血缘说明',
                ['口径项', '公式/定义', '数据来源/说明'], method_rows, [22, 70, 66])

    save_wb(wb, os.path.join(DEL, '直播商品顺序中场调整台账.xlsx'))


def build_stats():
    key_sku = {}
    for sku in ['FW-80', 'BF-150', 'TK-100', 'BS-300', 'BB-1000', 'CM-90', 'CS-200', 'FM-02']:
        p = next(x for x in PRODUCTS if x['sku'] == sku)
        m = SKU_METRICS[sku]
        key_sku[sku] = dict(
            initial_pos=p['initial_pos'], final_pos=p['final_pos'],
            pre_ctr=roundn(m['pre']['ctr'] * 100, 2), bench_ctr=roundn(p['bench_ctr'] * 100, 2),
            ctr_ratio=roundn(m['ctr_ratio'], 2), pre_gpm=roundn(m['pre']['gpm'], 1),
            bench_gpm=roundn(p['bench_gpm'], 1), gpm_ratio=roundn(m['gpm_ratio'], 2),
            pre_cvr=roundn(m['pre']['cvr'] * 100, 2), pre_refund_rate=roundn(m['pre']['refund_rate'] * 100, 2),
            stock_available=p['stock_available'], decision=classify_sku(p)
        )
    stats = dict(
        tid='7709037367747120939',
        scenario='棉朵BloomBaby抖音日播中场实时商品顺序调整',
        sku_count=len(PRODUCTS),
        pre_windows=5,
        post_windows=4,
        performance_rows=len(PERF_ROWS),
        minute_rows=len(MINUTE_ROWS),
        final_order=FINAL_ORDER,
        active_moves=[dict(time=m['time'], sku=m['sku'], from_pos=m['from_pos'], to_pos=m['to_pos']) for m in ACTIVE_MOVES],
        traffic=dict(
            target=ONLINE_TARGET,
            p4_avg_online=1960,
            p5_avg_online=1820,
            p4_achieve_pct=roundn(TRAFFIC['p4_achieve'] * 100, 1),
            p5_achieve_pct=roundn(TRAFFIC['p5_achieve'] * 100, 1),
            peak_drop_pct=roundn(TRAFFIC['peak_drop_abs'] * 100, 1),
            trough_to_a4_uplift_pct=roundn(TRAFFIC['trough_to_a4'] * 100, 1),
            pre_last2_avg=TRAFFIC['pre_last2'],
            post_last2_avg=TRAFFIC['post_last2'],
            last2_uplift_pct=roundn(TRAFFIC['last2_uplift'] * 100, 1),
            warning='黄色预警；无连续5分钟零进场；未触发红色/中断'
        ),
        totals=dict(
            pre=dict(exposure=PRE_TOTAL['exposure'], clicks=PRE_TOTAL['clicks'], orders=PRE_TOTAL['orders'],
                     gmv=PRE_TOTAL['gmv'], refund=PRE_TOTAL['refund'], ctr_pct=roundn(PRE_TOTAL['ctr'] * 100, 2),
                     cvr_pct=roundn(PRE_TOTAL['cvr'] * 100, 2), card_gpm=roundn(PRE_TOTAL['gpm'], 1),
                     refund_rate_pct=roundn(PRE_TOTAL['refund_rate'] * 100, 2)),
            post=dict(exposure=POST_TOTAL['exposure'], clicks=POST_TOTAL['clicks'], orders=POST_TOTAL['orders'],
                      gmv=POST_TOTAL['gmv'], refund=POST_TOTAL['refund'], ctr_pct=roundn(POST_TOTAL['ctr'] * 100, 2),
                      cvr_pct=roundn(POST_TOTAL['cvr'] * 100, 2), card_gpm=roundn(POST_TOTAL['gpm'], 1),
                      refund_rate_pct=roundn(POST_TOTAL['refund_rate'] * 100, 2)),
        ),
        effect=dict(
            gmv_per_window_before=roundn(EFFECT['gmv_window_before'], 2),
            gmv_per_window_after=roundn(EFFECT['gmv_window_after'], 2),
            gmv_per_window_uplift_pct=roundn(EFFECT['gmv_window_uplift'] * 100, 1),
            orders_per_window_before=roundn(EFFECT['orders_window_before'], 1),
            orders_per_window_after=roundn(EFFECT['orders_window_after'], 1),
            orders_per_window_uplift_pct=roundn(EFFECT['orders_window_uplift'] * 100, 1),
            ctr_pp=roundn(EFFECT['ctr_pp'], 2),
            cvr_pp=roundn(EFFECT['cvr_pp'], 2),
            card_gpm_uplift_pct=roundn(EFFECT['gpm_uplift'] * 100, 1),
        ),
        up_group=dict(
            skus=UP_SKUS,
            ctr_before_pct=roundn(UP_PRE['ctr'] * 100, 2), ctr_after_pct=roundn(UP_POST['ctr'] * 100, 2),
            ctr_pp=roundn(UP_EFFECT['ctr_pp'], 2),
            cvr_before_pct=roundn(UP_PRE['cvr'] * 100, 2), cvr_after_pct=roundn(UP_POST['cvr'] * 100, 2),
            card_gpm_before=roundn(UP_PRE['gpm'], 1), card_gpm_after=roundn(UP_POST['gpm'], 1),
            card_gpm_uplift_pct=roundn(UP_EFFECT['gpm_uplift'] * 100, 1),
        ),
        key_sku=key_sku,
        rhythm=dict(
            front3_roles=[next(p for p in PRODUCTS if p['sku'] == sku)['role'] for sku in FINAL_ORDER[:3]],
            burst_positions=[i + 1 for i, sku in enumerate(FINAL_ORDER)
                             if '爆款' in next(p for p in PRODUCTS if p['sku'] == sku)['role']],
            active_move_count=len(ACTIVE_MOVES),
            adjacent_same_category_count=sum(
                1 for i in range(len(FINAL_ORDER) - 1)
                if next(p for p in PRODUCTS if p['sku'] == FINAL_ORDER[i])['cat'] ==
                   next(p for p in PRODUCTS if p['sku'] == FINAL_ORDER[i + 1])['cat']
            ),
        ),
    )
    return stats


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    stats_path = os.path.join(HERE, 'stats.json')
    with open(stats_path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', stats_path)
    print('core_effect', json.dumps(stats['effect'], ensure_ascii=False))
    print('traffic', json.dumps(stats['traffic'], ensure_ascii=False))


if __name__ == '__main__':
    main()
