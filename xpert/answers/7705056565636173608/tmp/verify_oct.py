#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""独立复算校验：从 attachments/*.xlsx 重读数据，按附件06口径重算10月指标，与derived对比。"""
import sys, json, datetime as dt
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave45_common as W
from openpyxl import load_workbook

BASE = '/Users/pray/project/xpert/answers/7705056565636173608'
OCT = (dt.date(2025, 10, 1), dt.date(2025, 10, 31))
SEP = (dt.date(2025, 9, 1), dt.date(2025, 9, 30))
SLA = {'Amazon US': 12, 'Amazon DE': 12, 'Amazon UK': 12, 'TikTok Shop US': 8,
       'TikTok Shop UK': 8, 'MercadoLibre MX': 24, 'Shopify US': 12, 'Shopify EU': 12}

def read_rows(path, sheet=None):
    wb = load_workbook(path, read_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    hdr_i = next(i for i, r in enumerate(rows) if r and r[0] and str(r[0]) not in ('棉朵BloomBaby ·', '说明'))
    # find header row = first row that looks like headers (contains known col)
    hdr_i = None
    for i, r in enumerate(rows):
        if r and r[0] in ('工单号', '订单号', '退货单号', '评价ID', '记录ID', '渠道'):
            hdr_i = i
            break
    assert hdr_i is not None, path
    headers = [str(h) for h in rows[hdr_i]]
    out = []
    for r in rows[hdr_i + 1:]:
        if not r or r[0] in (None, '') or str(r[0]).startswith('说明'):
            continue
        out.append(dict(zip(headers, r)))
    return out

# 附件01 工单
tk = read_rows(f'{BASE}/attachments/附件01_客服工单系统导出.xlsx')
print('xlsx tickets rows:', len(tk))
tk_oct = W.ticket_metrics(tk, *OCT, SLA)
d = json.load(open(f'{BASE}/tmp/derived_oct.json'))
exp = d['oct']['tickets']
for k in ('valid_n', 'frt_n', 'res_n'):
    assert tk_oct[k] == exp[k], (k, tk_oct[k], exp[k])
for k in ('frt_mean', 'frt_med', 'frt_p90', 'sla_rate', 'res_mean', 'res_med', 'resolve_rate'):
    assert abs(tk_oct[k] - exp[k]) < 1e-9, (k, tk_oct[k], exp[k])
print('tickets OK:', {k: round(v, 3) if isinstance(v, float) else v for k, v in tk_oct.items()})

# 附件02 NPS
nps_oct_rows = read_rows(f'{BASE}/attachments/附件02_NPS调查原始数据.xlsx', 'NPS_202510')
nv = W.nps_value(nps_oct_rows, *OCT)
assert nv['n'] == d['oct']['nps']['n'] and nv['nps'] == d['oct']['nps']['nps'], (nv, d['oct']['nps'])
print('nps OK:', nv)

# 附件03 CSAT
cs = read_rows(f'{BASE}/attachments/附件03_CSAT评价记录.xlsx')
cs_oct = W.csat_stats(cs, *OCT)
for src in ('工单结案回访', '妥投回访'):
    a, b = cs_oct[src], d['oct']['csat'][src]
    assert a['n'] == b['n'] and abs(a['mean'] - b['mean']) < 1e-9, (src, a, b)
print('csat OK:', cs_oct)

# 附件04 订单
od = read_rows(f'{BASE}/attachments/附件04_订单履约数据.xlsx')
print('xlsx orders rows:', len(od))
od_oct = W.order_metrics(od, *OCT)
exp_od = d['oct']['orders']
for k in ('n_orders', 'n_delivered', 'n_ontime', 'n_abn', 'n_transit', 'n_cancel'):
    assert od_oct[k] == exp_od[k], (k, od_oct[k], exp_od[k])
for k in ('ontime_rate', 'abn_rate', 'late_mean_h'):
    assert abs(od_oct[k] - exp_od[k]) < 1e-6, (k, od_oct[k], exp_od[k])
print('orders OK:', {k: (round(v, 4) if isinstance(v, float) else v) for k, v in od_oct.items()})

# 附件05 退货
rt = read_rows(f'{BASE}/attachments/附件05_退货退款记录.xlsx')
print('xlsx returns rows:', len(rt))
rt_oct = W.return_metrics(rt, *OCT, od_oct['n_orders'])
exp_rt = d['oct']['returns']
for k in ('n_rows', 'ret_orders', 'swap_orders', 'rf_orders', 'refund_cny'):
    assert rt_oct[k] == exp_rt[k], (k, rt_oct[k], exp_rt[k])
for k in ('ret_rate', 'swap_rate'):
    assert abs(rt_oct[k] - exp_rt[k]) < 1e-9, (k, rt_oct[k], exp_rt[k])
print('returns OK:', rt_oct)
print('ALL VERIFIED')
