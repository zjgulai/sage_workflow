#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7705056603682623295 计算客户体验指标 — 双11第一周(11-08~11-14)CX监控周报
附件01 工单(本地创建时间 11-04~11-17，含双边界)
附件02 NPS 2025-11H1 原始数据(11-01~11-15，按日可切周)
附件03 CSAT评价记录(回收日期 11-01~11-17)
附件04 订单履约(下单时间 11-04~11-17 UTC)
附件05 退货退款(申请日期 11-01~11-17)
附件06 指标口径+监控阈值+10月基线(聚合值)
产出 derived_w1.json 供 golden/deliverable/spec/verify 使用。
"""
import os, sys, json, datetime as dt
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave45_common as W
from openpyxl import Workbook

TID = '7705056603682623295'
BASE = f'/Users/pray/project/xpert/answers/{TID}'
OUT = f'{BASE}/attachments'
os.makedirs(OUT, exist_ok=True)

u = W.load_universe()

def sheet(wb, name, title, headers, rows, notes=None):
    ws = wb.create_sheet(name)
    ws.append([title]); ws.append(headers)
    for r in rows:
        ws.append(r)
    if notes:
        ws.append([])
        for n in notes:
            ws.append(['说明', n])
    return ws

# ============ 附件01 工单 ============
tk_rows = W.all_ticket_export_rows(u['tickets'])
tk_exp = [r for r in tk_rows if '2025-10-30' <= str(r['创建时间'])[:10] <= '2025-11-17']
tk_exp.sort(key=lambda r: r['工单号'])
print('附件01 tickets exported:', len(tk_exp))
wb = Workbook(write_only=True)
sheet(wb, '工单明细', '棉朵BloomBaby · 双11第一周CX监控 · 附件01 客服工单系统导出',
      W.TICKET_EXPORT_COLS, [[r[c] for c in W.TICKET_EXPORT_COLS] for r in tk_exp],
      notes=['本表按渠道本地时间导出：MercadoLibre渠道工单时间戳为墨西哥城时间(UTC-6)，其余渠道为UTC；统计11-08~11-14监控周指标须先统一换算为UTC再按创建日期过滤。',
             '首次响应时间=首次人工响应时间，自动应答/机器人回复不计入；渠道上报FRT为各渠道客服系统原生字段，单位混用(分钟/小时)仅供参考，不作为统计口径。',
             '导出范围为本地创建时间2025-10-30至11-17，含对比周与监控周完整窗口及边界记录；是否测试单/是否垃圾邮件为导出标记。'])
wb.save(f'{OUT}/附件01_客服工单系统导出_双11监控周.xlsx')

# ============ 附件02 NPS ============
wb = Workbook(write_only=True)
rows = u['nps']['2025-11H1']
sheet(wb, 'NPS_2025-11H1', '棉朵BloomBaby · NPS调查原始数据 · 2025-11H1（11-01~11-15）',
      ['记录ID', '客户ID', '日期', '触达渠道', '国家', '评分', '开放反馈'],
      [[r['记录ID'], r['客户ID'], r['日期'], r['触达渠道'], r['国家'], r['评分'], r['开放反馈']] for r in rows],
      notes=['评分为0-10整数；同一客户ID保留首次提交（按提交日期去重）；评分超出0-10或非整数为无效样本。',
             '日期为调查提交日期；监控周(11-08~11-14)与对比周(11-01~11-07)NPS均可由本表按日期切片计算。'])
wb.save(f'{OUT}/附件02_NPS调查原始数据_2025年11月上半月.xlsx')
print('附件02 NPS 11H1:', len(rows))

# ============ 附件03 CSAT ============
csat_exp = [r for r in u['csat'] if '2025-10-30' <= r['日期'] <= '2025-11-17']
csat_exp.sort(key=lambda r: r['评价ID'])
print('附件03 csat exported:', len(csat_exp))
wb = Workbook(write_only=True)
sheet(wb, 'CSAT评价', '棉朵BloomBaby · CSAT评价记录（回收日期2025-10-30至11-17）',
      ['评价ID', '来源', '关联单号', '渠道', '国家', '日期', '评分'],
      [[r['评价ID'], r['来源'], r['关联单号'], r['渠道'], r['国家'], r['日期'], r['评分']] for r in csat_exp],
      notes=['评分为1-5整数；同一(来源,关联单号)多次评价按口径去重保留最新；越界评分为无效样本。',
             '来源=工单结案回访 度量服务满意度；来源=妥投回访 度量妥投体验满意度，两口径分开统计不混合。',
             '日期为评价回收日期；监控周与对比周CSAT均可由本表按日期切片计算。'])
wb.save(f'{OUT}/附件03_CSAT评价记录_双11监控周.xlsx')

# ============ 附件04 订单 ============
od_rows = W.all_order_export_rows(u['orders'])
od_exp = [r for r in od_rows if '2025-10-20' <= r['下单时间'][:10] <= '2025-11-17']
od_exp.sort(key=lambda r: r['订单号'])
print('附件04 orders exported:', len(od_exp))
wb = Workbook(write_only=True)
sheet(wb, '订单履约', '棉朵BloomBaby · 双11第一周CX监控 · 附件04 订单履约数据',
      W.ORDER_EXPORT_COLS, [[r[c] for c in W.ORDER_EXPORT_COLS] for r in od_exp],
      notes=['下单时间为UTC；MercadoLibre渠道实际时效以"天"记录（1天=24小时），其余渠道以"小时"记录，比较前须统一换算为小时。',
             '履约状态∈{已妥投,运输中,已取消,签收异常}；运输中与已取消无实际时效；签收异常为已送达但破损/丢件/短少。',
             '妥投时间为UTC妥投时间戳，可用于按妥投周切片；监控周尾段(11-11后)下单订单多仍在运输中，妥投类指标存在右截断，须在报告中注明。',
             '导出范围为下单时间2025-10-20至11-17；10-20~10-31为边界噪声，用于保证监控周内妥投订单的下单记录完整。'])
wb.save(f'{OUT}/附件04_订单履约数据_双11监控周.xlsx')

# ============ 附件05 退货退款 ============
rt_rows = W.all_return_export_rows(u['returns'])
rt_exp = [r for r in rt_rows if '2025-10-30' <= r['申请日期'] <= '2025-11-17']
rt_exp.sort(key=lambda r: r['退货单号'])
print('附件05 returns exported:', len(rt_exp))
wb = Workbook(write_only=True)
sheet(wb, '退货退款', '棉朵BloomBaby · 双11第一周CX监控 · 附件05 退货退款记录',
      W.RETURN_EXPORT_COLS, [[r[c] for c in W.RETURN_EXPORT_COLS] for r in rt_exp],
      notes=['申请日期为退货/退款申请创建日期；本表含对比周/监控周完整窗口及前后边界记录，统计11-08~11-14指标须按申请日期过滤。',
             '类型∈{退货退款,换货,仅退款}；仅退款为未退货的补偿性退款；同一订单号可能有多条退货记录，退货率按订单号去重。',
             '实际退款金额为原币金额，币种见"币种"列；已拒绝与换货记录实际退款金额为0。'])
wb.save(f'{OUT}/附件05_退货退款记录_双11监控周.xlsx')

# ============ 指标计算 ============
WIN = (dt.date(2025, 11, 8), dt.date(2025, 11, 14))    # 监控周
PREV = (dt.date(2025, 11, 1), dt.date(2025, 11, 7))    # 对比周
SLA = {'Amazon US': 12, 'Amazon DE': 12, 'Amazon UK': 12, 'TikTok Shop US': 8,
       'TikTok Shop UK': 8, 'MercadoLibre MX': 24, 'Shopify US': 12, 'Shopify EU': 12}
LEAK_LABELS = {'漏尿', '渗漏', '闷湿', '纸尿裤漏', '红屁屁', '闷热'}
SPECIAL_GROUPS = {
    'leak': {'漏尿', '渗漏', '闷湿', '纸尿裤漏', '红屁屁', '闷热'},
    'ontime_issue': {'物流时效', '配送延迟', '配送太慢', '物流问题-时效', '妥投延迟', '配送时效咨询', '多久发货'},
    'refund_progress': {'退货进度', '退款进度', '退货流程', '退款慢', '退货到哪了'},
}

def win_rows_tk(t0, t1):
    return [r for r in tk_exp
            if W.in_win(W.local_to_utc(r['渠道'], r['创建时间']), t0, t1)]

def win_rows_od(t0, t1):
    return [r for r in od_exp
            if W.pt(r['下单时间']) and t0 <= W.pt(r['下单时间']).date() <= t1]

def win_rows_rt(t0, t1):
    return [r for r in rt_exp
            if W.pt(r['申请日期']) and t0 <= W.pt(r['申请日期']).date() <= t1]

tk_win = W.ticket_metrics(tk_exp, *WIN, SLA)
tk_prev = W.ticket_metrics(tk_exp, *PREV, SLA)

nps_rows = [dict(r) for r in u['nps']['2025-11H1']]
nps_win = W.nps_value(nps_rows, *WIN)
nps_prev = W.nps_value(nps_rows, *PREV)

all_csat = [dict(r) for r in csat_exp]
csat_win = W.csat_stats(all_csat, *WIN)
csat_prev = W.csat_stats(all_csat, *PREV)

od_win = W.order_metrics(od_exp, *WIN)
od_prev = W.order_metrics(od_exp, *PREV)
rt_win = W.return_metrics(win_rows_rt(*WIN), *WIN, od_win['n_orders'])
rt_prev = W.return_metrics(win_rows_rt(*PREV), *PREV, od_prev['n_orders'])

# 专项监控：监控周/对比周有效工单中标签∈专项标签组计数（口径K-017）
def special_count(t0, t1):
    """返回 {group: {'n':int,'daily':{date:count}}}"""
    out = {g: {'n': 0, 'daily': {}} for g in SPECIAL_GROUPS}
    for r in win_rows_tk(t0, t1):
        if r['是否测试单'] == '是' or r['是否垃圾邮件'] == '是':
            continue
        lab = str(r['问题分类_标签']).strip()
        d = W.local_to_utc(r['渠道'], r['创建时间']).date().isoformat()
        for g, labels in SPECIAL_GROUPS.items():
            if lab in labels:
                out[g]['n'] += 1
                out[g]['daily'][d] = out[g]['daily'].get(d, 0) + 1
    return out
special_win = special_count(*WIN)
special_prev = special_count(*PREV)
leak_win, leak_win_daily = special_win['leak']['n'], special_win['leak']['daily']
leak_prev, leak_prev_daily = special_prev['leak']['n'], special_prev['leak']['daily']

# 分渠道（监控周）
ch_ticket = {}
for ch in SLA:
    sub = win_rows_tk(*WIN)
    sub = [r for r in sub if r['渠道'] == ch]
    ch_ticket[ch] = W.ticket_metrics(sub, *WIN, SLA)
ch_order = {}
for ch in SLA:
    sub = [r for r in win_rows_od(*WIN) if r['渠道'] == ch]
    ch_order[ch] = W.order_metrics(sub, *WIN)
# 分渠道退货率（监控周）
ch_ret = {}
for ch in SLA:
    sub_rt = [r for r in win_rows_rt(*WIN) if r['渠道'] == ch]
    n_ord = sum(1 for r in win_rows_od(*WIN) if r['渠道'] == ch)
    ch_ret[ch] = W.return_metrics(sub_rt, *WIN, n_ord)

# 分品类（监控周）：订单量 + 退货率
cat_stats = {}
od_w = win_rows_od(*WIN); rt_w = win_rows_rt(*WIN)
for cat in sorted({r['品类'] for r in od_w} | {r['品类'] for r in rt_w}):
    n_ord = sum(1 for r in od_w if r['品类'] == cat)
    sub_rt = [r for r in rt_w if r['品类'] == cat]
    cat_stats[cat] = {'n_orders': n_ord, **W.return_metrics(sub_rt, *WIN, n_ord)}

# 日度趋势（监控周7天，UTC口径）
daily = {}
d0 = WIN[0]
for i in range(7):
    d = d0 + dt.timedelta(days=i)
    tk_d = [r for r in win_rows_tk(d, d)]
    od_d = [r for r in win_rows_od(d, d)]
    tm = W.ticket_metrics(tk_d, d, d, SLA)
    om = W.order_metrics(od_d, d, d)
    # 当日妥投量（按妥投时间切片，体验口径）
    n_del_today = sum(1 for r in od_exp
                      if r['妥投时间'] and W.pt(r['妥投时间']).date() == d)
    daily[d.isoformat()] = {
        'tickets': tm['valid_n'], 'frt_mean': tm['frt_mean'], 'sla_rate': tm['sla_rate'],
        'orders': om['n_orders'], 'delivered_today': n_del_today,
        'leak': leak_win_daily.get(d.isoformat(), 0),
    }

# 10月基线（沿用任务A已验证结果）+ 10月专项标签计数（同口径K-017）
oct_base = json.load(open('/Users/pray/project/xpert/answers/7705056565636173608/tmp/derived_oct.json'))
OCT = (dt.date(2025, 10, 1), dt.date(2025, 10, 31))
oct_special = {g: 0 for g in SPECIAL_GROUPS}
for r in tk_rows:
    if r['是否测试单'] == '是' or r['是否垃圾邮件'] == '是':
        continue
    if not W.in_win(W.local_to_utc(r['渠道'], r['创建时间']), *OCT):
        continue
    lab = str(r['问题分类_标签']).strip()
    for g, labels in SPECIAL_GROUPS.items():
        if lab in labels:
            oct_special[g] += 1

derived = {
    'win': WIN[0].isoformat(), 'prev': PREV[0].isoformat(),
    'tickets': {'win': tk_win, 'prev': tk_prev},
    'nps': {'win': nps_win, 'prev': nps_prev},
    'csat': {'win': csat_win, 'prev': csat_prev},
    'orders': {'win': od_win, 'prev': od_prev},
    'returns': {'win': rt_win, 'prev': rt_prev},
    'special': {'win': special_win, 'prev': special_prev},
    'leak': {'win': leak_win, 'prev': leak_prev,
             'win_daily': leak_win_daily, 'prev_daily': leak_prev_daily},
    'ch_ticket': ch_ticket, 'ch_order': ch_order, 'ch_ret': ch_ret,
    'cat_stats': cat_stats, 'daily': daily,
    'oct_base': oct_base, 'oct_special': oct_special,
    'counts': {'tk_exp': len(tk_exp), 'od_exp': len(od_exp), 'rt_exp': len(rt_exp),
               'csat_exp': len(csat_exp), 'nps_11h1': len(nps_rows)},
}
with open(f'{BASE}/tmp/derived_w1.json', 'w') as f:
    json.dump(derived, f, ensure_ascii=False, indent=1, default=str)
print(json.dumps({'tk_win': {k: (round(v, 3) if isinstance(v, float) else v) for k, v in tk_win.items()},
                  'tk_prev': {k: (round(v, 3) if isinstance(v, float) else v) for k, v in tk_prev.items()},
                  'nps_win': nps_win, 'nps_prev': nps_prev,
                  'od_win': {k: (round(v, 4) if isinstance(v, float) else v) for k, v in od_win.items()},
                  'od_prev': {k: (round(v, 4) if isinstance(v, float) else v) for k, v in od_prev.items()},
                  'rt_win': rt_win, 'rt_prev': rt_prev,
                  'leak': {'win': leak_win, 'prev': leak_prev},
                  'csat_win': csat_win, 'csat_prev': csat_prev},
                 ensure_ascii=False, indent=1, default=str))
print('done')
