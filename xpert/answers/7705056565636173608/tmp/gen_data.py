#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7705056565636173608 计算客户体验指标 — 10月月度CX指标
附件01 工单(本地创建时间 09-28~11-03，含双边界噪声)
附件02 NPS三周期原始数据
附件03 CSAT评价记录(回收日期 09-25~11-10)
附件04 订单履约(下单时间 09-28~11-03 UTC)
附件05 退货退款(申请日期 09-25~11-10)
附件06 指标口径与历史基准(Sep基线由同口径计算)
产出 derived.json 供 golden/deliverable/spec 使用。
"""
import os, sys, json, datetime as dt
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave45_common as W
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

TID = '7705056565636173608'
BASE = f'/Users/pray/project/xpert/answers/{TID}'
OUT = f'{BASE}/attachments'
os.makedirs(OUT, exist_ok=True)

u = W.load_universe()
HDR_FILL = PatternFill('solid', fgColor='D9E1F2')
HDR_FONT = Font(bold=True)

def sheet(wb, name, title, headers, rows, notes=None):
    ws = wb.create_sheet(name)
    ws.append([title])
    ws.append(headers)
    for r in rows:
        ws.append(r)
    if notes:
        ws.append([])
        for n in notes:
            ws.append(['说明', n])
    return ws

# ============ 附件01 工单 ============
tk_rows = W.all_ticket_export_rows(u['tickets'])
win_lo, win_hi = '2025-09-28', '2025-11-03'
tk_exp = [r for r in tk_rows
          if win_lo <= str(r['创建时间'])[:10] <= win_hi]
tk_exp.sort(key=lambda r: r['工单号'])
print('附件01 tickets exported:', len(tk_exp))
wb = Workbook(write_only=True)
sheet(wb, '工单明细', '棉朵BloomBaby · 2025年10月客户体验指标 · 附件01 客服工单系统导出',
      W.TICKET_EXPORT_COLS, [[r[c] for c in W.TICKET_EXPORT_COLS] for r in tk_exp],
      notes=['本表按渠道本地时间导出：MercadoLibre渠道工单时间戳为墨西哥城时间(UTC-6)，其余渠道为UTC；统计10月指标须先统一换算为UTC再按创建日期过滤。',
             '首次响应时间=首次人工响应时间，自动应答/机器人回复不计入；渠道上报FRT为各渠道客服系统原生字段，单位混用(分钟/小时)仅供参考，不作为统计口径。',
             '导出范围为本地创建时间2025-09-28至11-03，含跨月边界记录；是否测试单/是否垃圾邮件为导出标记。'])
wb.save(f'{OUT}/附件01_客服工单系统导出.xlsx')

# ============ 附件02 NPS ============
wb = Workbook(write_only=True)
for tag in ('2025-09', '2025-10', '2025-11H1'):
    rows = u['nps'][tag]
    sheet(wb, f'NPS_{tag.replace("-", "")}', f'棉朵BloomBaby · NPS调查原始数据 · {tag}',
          ['记录ID', '客户ID', '日期', '触达渠道', '国家', '评分', '开放反馈'],
          [[r['记录ID'], r['客户ID'], r['日期'], r['触达渠道'], r['国家'], r['评分'], r['开放反馈']] for r in rows],
          notes=['评分为0-10整数；同一客户ID同期多次提交按口径去重（保留首次提交）；评分超出0-10或非整数为无效样本。'])
wb.save(f'{OUT}/附件02_NPS调查原始数据.xlsx')
print('附件02 NPS sheets:', {k: len(v) for k, v in u['nps'].items()})

# ============ 附件03 CSAT ============
csat_exp = [r for r in u['csat'] if '2025-09-25' <= r['日期'] <= '2025-11-10']
csat_exp.sort(key=lambda r: r['评价ID'])
print('附件03 csat exported:', len(csat_exp))
wb = Workbook(write_only=True)
sheet(wb, 'CSAT评价', '棉朵BloomBaby · CSAT评价记录（回收日期2025-09-25至11-10）',
      ['评价ID', '来源', '关联单号', '渠道', '国家', '日期', '评分'],
      [[r['评价ID'], r['来源'], r['关联单号'], r['渠道'], r['国家'], r['日期'], r['评分']] for r in csat_exp],
      notes=['评分为1-5整数；同一(来源,关联单号)多次评价按口径去重保留最新；越界评分为无效样本。',
             '来源=工单结案回访 度量服务满意度；来源=妥投回访 度量妥投体验满意度，两口径分开统计不混合。'])
wb.save(f'{OUT}/附件03_CSAT评价记录.xlsx')

# ============ 附件04 订单 ============
od_rows = W.all_order_export_rows(u['orders'])
od_exp = [r for r in od_rows if '2025-09-28' <= r['下单时间'][:10] <= '2025-11-03']
od_exp.sort(key=lambda r: r['订单号'])
print('附件04 orders exported:', len(od_exp))
wb = Workbook(write_only=True)
sheet(wb, '订单履约', '棉朵BloomBaby · 2025年10月客户体验指标 · 附件04 订单履约数据',
      W.ORDER_EXPORT_COLS, [[r[c] for c in W.ORDER_EXPORT_COLS] for r in od_exp],
      notes=['下单时间为UTC；MercadoLibre渠道实际时效以"天"记录（1天=24小时），其余渠道以"小时"记录，比较前须统一换算为小时。',
             '履约状态∈{已妥投,运输中,已取消,签收异常}；运输中与已取消无实际时效；签收异常为已送达但破损/丢件/短少。',
             '导出范围为下单时间2025-09-28至11-03，含跨月边界记录。'])
wb.save(f'{OUT}/附件04_订单履约数据.xlsx')

# ============ 附件05 退货退款 ============
rt_rows = W.all_return_export_rows(u['returns'])
rt_exp = [r for r in rt_rows if '2025-09-25' <= r['申请日期'] <= '2025-11-10']
rt_exp.sort(key=lambda r: r['退货单号'])
print('附件05 returns exported:', len(rt_exp))
wb = Workbook(write_only=True)
sheet(wb, '退货退款', '棉朵BloomBaby · 2025年10月客户体验指标 · 附件05 退货退款记录',
      W.RETURN_EXPORT_COLS, [[r[c] for c in W.RETURN_EXPORT_COLS] for r in rt_exp],
      notes=['申请日期为退货/退款申请创建日期；本表含跨月边界记录，统计10月指标须按申请日期过滤至2025-10-01~10-31。',
             '类型∈{退货退款,换货,仅退款}；仅退款为未退货的补偿性退款；同一订单号可能有多条退货记录，退货率按订单号去重。',
             '实际退款金额为原币金额，币种见"币种"列；已拒绝与换货记录实际退款金额为0。'])
wb.save(f'{OUT}/附件05_退货退款记录.xlsx')

# ============ 指标计算 ============
OCT = (dt.date(2025, 10, 1), dt.date(2025, 10, 31))
SEP = (dt.date(2025, 9, 1), dt.date(2025, 9, 30))
SLA = {'Amazon US': 12, 'Amazon DE': 12, 'Amazon UK': 12, 'TikTok Shop US': 8,
       'TikTok Shop UK': 8, 'MercadoLibre MX': 24, 'Shopify US': 12, 'Shopify EU': 12}

# 工单：用导出行（全部宇宙工单的导出格式）计算，窗口过滤
all_tk_exp = W.all_ticket_export_rows(u['tickets'])
tk_oct = W.ticket_metrics(all_tk_exp, *OCT, SLA)
tk_sep = W.ticket_metrics(all_tk_exp, *SEP, SLA)
# NPS
nps_oct = {}
for tag, win in [('2025-09', SEP), ('2025-10', OCT), ('2025-11H1', (dt.date(2025,11,1), dt.date(2025,11,15)))]:
    nps_oct[tag] = W.nps_value([dict(r) for r in u['nps'][tag]], *win)
# CSAT（导出行全集）
all_csat = [dict(r) for r in u['csat']]
csat_oct = W.csat_stats(all_csat, *OCT)
csat_sep = W.csat_stats(all_csat, *SEP)
# 订单
all_od_exp = W.all_order_export_rows(u['orders'])
od_oct = W.order_metrics(all_od_exp, *OCT)
od_sep = W.order_metrics(all_od_exp, *SEP)
# 退货（订单总数分母 = 窗口内订单数）
rt_oct = W.return_metrics(rt_exp, *OCT, od_oct['n_orders'])
rt_sep = W.return_metrics(W.all_return_export_rows(u['returns']), *SEP, od_sep['n_orders'])
# 分渠道/分品类/周度（10月）
def agg_by(rows, keyfn, metfn):
    groups = {}
    for r in rows:
        groups.setdefault(keyfn(r), []).append(r)
    return {k: metfn(v) for k, v in groups.items()}

# 分渠道工单指标（10月）
tk_oct_rows = [r for r in all_tk_exp
               if W.in_win(W.local_to_utc(r['渠道'], r['创建时间']), *OCT)]
ch_ticket = {}
for ch in SLA:
    sub = [r for r in tk_oct_rows if r['渠道'] == ch]
    ch_ticket[ch] = W.ticket_metrics(sub, *OCT, SLA)
# 分渠道订单指标
od_oct_rows = [r for r in all_od_exp
               if W.pt(r['下单时间']) and OCT[0] <= W.pt(r['下单时间']).date() <= OCT[1]]
ch_order = {}
for ch in SLA:
    sub = [r for r in od_oct_rows if r['渠道'] == ch]
    ch_order[ch] = W.order_metrics(sub, *OCT)
# 分品类退货率（10月，退货行 ∩ 品类）
rt_oct_rows = [r for r in rt_exp
               if W.pt(r['申请日期']) and OCT[0] <= W.pt(r['申请日期']).date() <= OCT[1]]
cat_ret = {}
for cat in sorted({r['品类'] for r in rt_oct_rows} | {r['品类'] for r in od_oct_rows}):
    sub_rt = [r for r in rt_oct_rows if r['品类'] == cat]
    n_ord = sum(1 for r in od_oct_rows if r['品类'] == cat)
    m = W.return_metrics(sub_rt, *OCT, n_ord)
    cat_ret[cat] = m
# 周度趋势（ISO周，标注区间）
def iso_week_label(d):
    y, w, _ = d.isocalendar()
    return f'W{w}'
week_tk = {}
for r in tk_oct_rows:
    d = W.local_to_utc(r['渠道'], r['创建时间']).date()
    week_tk.setdefault(iso_week_label(d), []).append(r)
week_fr_t = {}
for w, rows in sorted(week_tk.items()):
    m = W.ticket_metrics(rows, *OCT, SLA)
    week_fr_t[w] = {'frt_mean': m['frt_mean'], 'sla_rate': m['sla_rate'], 'valid_n': m['valid_n']}
week_od = {}
for r in od_oct_rows:
    d = W.pt(r['下单时间']).date()
    week_od.setdefault(iso_week_label(d), []).append(r)
week_od_m = {}
for w, rows in sorted(week_od.items()):
    m = W.order_metrics(rows, *OCT)
    week_od_m[w] = {'ontime_rate': m['ontime_rate'], 'n_orders': m['n_orders']}

derived = {
    'oct': {'tickets': tk_oct, 'nps': nps_oct['2025-10'], 'csat': csat_oct,
            'orders': od_oct, 'returns': rt_oct},
    'sep': {'tickets': tk_sep, 'nps': nps_oct['2025-09'], 'csat': csat_sep,
            'orders': od_sep, 'returns': rt_sep},
    'novh1_nps': nps_oct['2025-11H1'],
    'ch_ticket': ch_ticket, 'ch_order': ch_order, 'cat_ret': cat_ret,
    'week_tk': week_fr_t, 'week_od': week_od_m,
    'counts': {'tk_exp': len(tk_exp), 'od_exp': len(od_exp), 'rt_exp': len(rt_exp),
               'csat_exp': len(csat_exp)},
}
with open(f'{BASE}/tmp/derived_oct.json', 'w') as f:
    json.dump(derived, f, ensure_ascii=False, indent=1, default=str)
print(json.dumps({'oct_tk': {k: (round(v, 3) if isinstance(v, float) else v) for k, v in tk_oct.items()},
                  'oct_od': {k: (round(v, 4) if isinstance(v, float) else v) for k, v in od_oct.items()},
                  'oct_rt': rt_oct, 'nps_oct': nps_oct['2025-10'],
                  'csat_oct': csat_oct}, ensure_ascii=False, indent=1, default=str))
print('done')
