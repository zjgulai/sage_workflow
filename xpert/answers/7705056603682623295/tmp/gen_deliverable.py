#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""deliverables/2025年11月8-14日双11第一周客户体验监控周报.xlsx"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

D = json.load(open('/Users/pray/project/xpert/answers/7705056603682623295/tmp/derived_w1.json'))
OUT = '/Users/pray/project/xpert/answers/7705056603682623295/deliverables/2025年11月8-14日双11第一周客户体验监控周报.xlsx'
O = D['oct_base']['oct']

HDR_FILL = PatternFill('solid', fgColor='305496')
HDR_FONT = Font(bold=True, color='FFFFFF', size=11)
TITLE_FONT = Font(bold=True, size=14)
WARN_FILL = PatternFill('solid', fgColor='FCE4D6')
OK_FILL = PatternFill('solid', fgColor='E2EFDA')
THIN = Border(*[Side(style='thin', color='B0B0B0')] * 4)
WRAP = Alignment(wrap_text=True, vertical='top')
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)

def pct(x):
    return f'{x*100:.1f}%' if x is not None else '—'

def chg(w, p):
    if w is None or p in (None, 0):
        return '—'
    return f'{(w - p) / p * 100:+.1f}%'

wb = Workbook()

# ============ Sheet1 指标总览 ============
ws = wb.active; ws.title = '指标总览'
ws.append(['棉朵BloomBaby · 双11第一周（2025-11-08~11-14）客户体验监控周报 · 指标总览'])
ws['A1'].font = TITLE_FONT
ws.append(['指标', '监控周(11-08~14)', '对比周(11-01~07)', '周环比', '2025-10月报值', '阈值判定', '口径备注'])
for c in ws[2]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN

def row_metric(name, wv, pv, ov, unit, note, alert):
    ws.append([name, wv, pv, chg(wv, pv) if isinstance(wv, (int, float)) else '—', ov, alert, note])
    for c in ws[ws.max_row]:
        c.border = THIN; c.alignment = WRAP
        if alert and ('预警' in alert or '严重' in alert):
            c.fill = WARN_FILL

tk_w, tk_p = D['tickets']['win'], D['tickets']['prev']
row_metric('有效工单量', tk_w['valid_n'], tk_p['valid_n'], f"{O['tickets']['valid_n']}单/月",
           '单', 'K-002；大促周工单量+116%', '橙·容量预警(T-10)')
row_metric('FRT均值', round(tk_w['frt_mean'], 2), round(tk_p['frt_mean'], 2),
           f"{round(O['tickets']['frt_mean'],2)}h(月)", '小时', 'K-003;n=%d' % tk_w['frt_n'], '橙·预警(T-02)')
row_metric('FRT中位数', round(tk_w['frt_med'], 2), round(tk_p['frt_med'], 2),
           f"{round(O['tickets']['frt_med'],2)}h(月)", '小时', '', '—')
row_metric('FRT P90', round(tk_w['frt_p90'], 2), round(tk_p['frt_p90'], 2),
           f"{round(O['tickets']['frt_p90'],2)}h(月)", '小时', '', '—')
row_metric('首次响应达标率', pct(tk_w['sla_rate']), pct(tk_p['sla_rate']),
           pct(O['tickets']['sla_rate']), '%', 'K-004;分渠道SLA', '红·严重(T-01)')
row_metric('解决时长均值', round(tk_w['res_mean'], 2), round(tk_p['res_mean'], 2),
           f"{round(O['tickets']['res_mean'],2)}h(月)", '小时', 'K-005;n=%d' % tk_w['res_n'], '—')
row_metric('工单解决率', pct(tk_w['resolve_rate']), pct(tk_p['resolve_rate']),
           pct(O['tickets']['resolve_rate']), '%', 'K-005', '橙·预警(T-03)')
row_metric('NPS', D['nps']['win']['nps'], D['nps']['prev']['nps'],
           f"{O['nps']['nps']}(月,n={O['nps']['n']})", '分', 'K-006;n=%d' % D['nps']['win']['n'], '红·严重(T-04)')
nw, np_ = D['csat']['win'], D['csat']['prev']
row_metric('CSAT(工单结案回访)', round(nw['工单结案回访']['mean'], 3), round(np_['工单结案回访']['mean'], 3),
           f"{round(O['csat']['工单结案回访']['mean'],3)}(月)", '分/5', 'K-007;n=%d' % nw['工单结案回访']['n'], '—')
row_metric('CSAT(妥投回访)', round(nw['妥投回访']['mean'], 3), round(np_['妥投回访']['mean'], 3),
           f"{round(O['csat']['妥投回访']['mean'],3)}(月)", '分/5', 'K-007;n=%d' % nw['妥投回访']['n'], '—')
ow, op = D['orders']['win'], D['orders']['prev']
row_metric('订单量(下单)', ow['n_orders'], op['n_orders'],
           f"{O['orders']['n_orders']}单/月", '单', 'K-008窗口=下单时间', '—')
row_metric('已妥投订单', ow['n_delivered'], op['n_delivered'],
           f"{O['orders']['n_delivered']}单/月", '单', '运输中%d/已取消%d' % (ow['n_transit'], ow['n_cancel']), '—')
row_metric('准时妥投率', pct(ow['ontime_rate']), pct(op['ontime_rate']),
           pct(O['orders']['ontime_rate']), '%', 'K-008;右截断见口径说明', '橙·预警(T-06)')
row_metric('妥投异常率', pct(ow['abn_rate']), pct(op['abn_rate']),
           pct(O['orders']['abn_rate']), '%', 'K-009;签收异常%d单' % ow['n_abn'], '橙·预警(T-07)')
rw, rp = D['returns']['win'], D['returns']['prev']
row_metric('退货率', pct(rw['ret_rate']), pct(rp['ret_rate']),
           pct(O['returns']['ret_rate']), '%', 'K-010;申请日口径', '—')
row_metric('换货率', pct(rw['swap_rate']), pct(rp['swap_rate']),
           pct(O['returns']['swap_rate']), '%', 'K-011', '—')
row_metric('仅退款订单', rw['rf_orders'], rp['rf_orders'],
           f"{O['returns']['rf_orders']}单/月", '单', 'K-012', '—')
row_metric('退款金额(CNY)', f"{rw['refund_cny']:,}", f"{rp['refund_cny']:,}",
           f"{O['returns']['refund_cny']:,}元/月", 'CNY元', 'K-013;状态=已完成折CNY', '—')
for j, w in enumerate([16, 16, 16, 12, 18, 14, 40], 1):
    ws.column_dimensions[chr(64 + j)].width = w
ws.append([])
ws.append(['备注', '阈值判定依据附件06"监控阈值"表T-01~T-10；周环比=监控周/对比周-1；10月基线为月报聚合值仅作量级参照（周量≈月量/4.4）。'])

# ============ Sheet2 日度趋势 ============
ws = wb.create_sheet('日度趋势')
ws.append(['日期(UTC)', '有效工单', 'FRT均值(h)', '首响达标率%', '订单量', '当日妥投量', '渗漏漏尿专项'])
for c in ws[1]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
for day in sorted(D['daily']):
    v = D['daily'][day]
    ws.append([day, v['tickets'],
               round(v['frt_mean'], 2) if v['frt_mean'] else '—',
               round(v['sla_rate'] * 100, 1) if v['sla_rate'] else '—',
               v['orders'], v['delivered_today'], v['leak']])
    for c in ws[ws.max_row]:
        c.border = THIN
ws.append(['合计/均值', sum(v['tickets'] for v in D['daily'].values()),
           round(sum(v['frt_mean'] * v['tickets'] for v in D['daily'].values()) /
                 sum(v['tickets'] for v in D['daily'].values()), 2),
           '', sum(v['orders'] for v in D['daily'].values()),
           sum(v['delivered_today'] for v in D['daily'].values()),
           sum(v['leak'] for v in D['daily'].values())])
for c in ws[ws.max_row]:
    c.font = Font(bold=True); c.border = THIN
for j, w in enumerate([14, 10, 11, 12, 10, 12, 14], 1):
    ws.column_dimensions[chr(64 + j)].width = w
ws.append([])
ws.append(['备注', '日度按UTC自然日分桶；"当日妥投量"按妥投时间切片（客户收货体验口径），与"订单量"（下单口径）分属不同分母；FRT均值行为当日有效工单FRT样本均值。'])

# ============ Sheet3 分渠道明细 ============
ws = wb.create_sheet('分渠道明细')
ws.append(['渠道', '有效工单', 'FRT均值h', '首响达标率%', '解决率%', '订单量', '已妥投', '准时妥投率%', '妥投异常率%', '退货率%'])
for c in ws[1]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
for ch in ['Amazon US', 'Amazon DE', 'Amazon UK', 'TikTok Shop US', 'TikTok Shop UK',
           'MercadoLibre MX', 'Shopify US', 'Shopify EU']:
    t = D['ch_ticket'][ch]; o = D['ch_order'][ch]; r = D['ch_ret'][ch]
    ws.append([ch, t['valid_n'],
               round(t['frt_mean'], 2) if t['frt_mean'] else '—',
               round(t['sla_rate'] * 100, 1) if t['sla_rate'] else '—',
               round(t['resolve_rate'] * 100, 1) if t['resolve_rate'] else '—',
               o['n_orders'], o['n_delivered'],
               round(o['ontime_rate'] * 100, 1) if o['ontime_rate'] else '—',
               round(o['abn_rate'] * 100, 1) if o['abn_rate'] else '—',
               round(r['ret_rate'] * 100, 2) if r['ret_rate'] else '—'])
    for c in ws[ws.max_row]:
        c.border = THIN
ws.append(['合计', tk_w['valid_n'], round(tk_w['frt_mean'], 2), round(tk_w['sla_rate'] * 100, 1),
           round(tk_w['resolve_rate'] * 100, 1), ow['n_orders'], ow['n_delivered'],
           round(ow['ontime_rate'] * 100, 1), round(ow['abn_rate'] * 100, 1),
           round(rw['ret_rate'] * 100, 2)])
for c in ws[ws.max_row]:
    c.font = Font(bold=True); c.border = THIN
for j, w in enumerate([18, 10, 10, 12, 10, 10, 10, 12, 12, 10], 1):
    ws.column_dimensions[chr(64 + j)].width = w
ws.append([])
ws.append(['备注', 'Amazon DE/UK首响达标率75-76%为全渠道最差（FRT均值9.2h）；MercadoLibre MX FRT均值13.71h但SLA=24h故达标率90.3%；妥投异常率TikTok Shop UK 5.9%、MercadoLibre 5.8%偏高。'])

# ============ Sheet4 分品类明细 ============
ws = wb.create_sheet('分品类明细')
ws.append(['品类', '订单量', '退货申请订单', '退货率%', '换货订单', '换货率%', '仅退款订单', '退款金额CNY'])
for c in ws[1]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
for cat in sorted(D['cat_stats'], key=lambda c: -D['cat_stats'][c]['n_orders']):
    m = D['cat_stats'][cat]
    ws.append([cat, m['n_orders'], m['ret_orders'],
               round(m['ret_rate'] * 100, 2) if m['ret_rate'] else '—',
               m['swap_orders'], round(m['swap_rate'] * 100, 2) if m['swap_rate'] else '—',
               m['rf_orders'], m['refund_cny']])
    for c in ws[ws.max_row]:
        c.border = THIN
ws.append(['合计', ow['n_orders'], rw['ret_orders'], round(rw['ret_rate'] * 100, 2),
           rw['swap_orders'], round(rw['swap_rate'] * 100, 2), rw['rf_orders'], rw['refund_cny']])
for c in ws[ws.max_row]:
    c.font = Font(bold=True); c.border = THIN
for j, w in enumerate([10, 10, 12, 10, 10, 10, 12, 14], 1):
    ws.column_dimensions[chr(64 + j)].width = w
ws.append([])
ws.append(['备注', '品类=订单/退货记录一级类目；退货率分母=该品类监控周下单订单数；消耗品（含NB-DB02）退货率6.38%为最高，与渗漏事件方向一致。'])

# ============ Sheet5 异常预警 ============
ws = wb.create_sheet('异常预警')
ws.append(['编号', '监控项', '监控周值', '对比周值', '阈值', '判定', '分级', '说明'])
for c in ws[1]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
ALERTS = [
    ('T-01', '首次响应达标率', '85.4%', '94.7%', '<95%预警;<90%严重', '严重', '红',
     '分渠道SLA判定；Amazon UK 75.8%、Amazon DE 76.1%最差'),
    ('T-02', 'FRT均值', '7.76h', '5.85h', '>6.5h预警;>8.0h严重', '预警', '橙',
     '周环比+32.5%；P90升至14.19h，长尾恶化'),
    ('T-03', '工单解决率', '85.1%', '87.9%', '<88%预警;<85%严重', '预警', '橙',
     '解决时长均值19.32h（对比周17.47h）'),
    ('T-04', 'NPS', '23', '33', '<30预警;<25严重', '严重', '红',
     'n=215；Detractor占比29.3%（对比周22.1%）'),
    ('T-05', 'CSAT(工单回访)', '4.096', '4.107', '<4.0预警', '正常', '—',
     'n=415；满意率75.9%（对比周81.3%小幅回落）'),
    ('T-05', 'CSAT(妥投回访)', '4.087', '4.102', '<4.0预警', '正常', '—',
     'n=149；满意率77.9%'),
    ('T-06', '准时妥投率', '86.57%', '89.21%', '<88%预警;<85%严重', '预警', '橙',
     '已妥投4,186单中按时3,624单；右截断见口径说明'),
    ('T-07', '妥投异常率', '4.28%', '1.75%', '>3.0%预警;>4.0%严重', '预警', '橙',
     '签收异常187单，环比量2.4倍'),
    ('T-08', '退货率', '3.82%', '5.39%', '>6.0%预警', '正常', '—',
     '申请日口径；大促退货高峰滞后体现，持续观察'),
    ('T-09', '渗漏漏尿专项工单', '337', '70', '周环比>+50%', '预警', '橙',
     '环比+178.5%；占有效工单11.1%（对比周8.6%）；10月周均63.2单'),
    ('T-10', '有效工单量', '3,034', '1,407', '周环比>+80%', '预警', '橙',
     '环比+115.6%；大促预期内但需排班与SLA保障'),
]
for a in ALERTS:
    ws.append(list(a))
    for c in ws[ws.max_row]:
        c.border = THIN; c.alignment = WRAP
        if a[5] == '严重':
            c.fill = PatternFill('solid', fgColor='F8CBAD')
        elif a[5] == '预警':
            c.fill = WARN_FILL
        elif a[5] == '正常':
            c.fill = OK_FILL
# 专项监控补充表
ws.append([])
ws.append(['专项监控（K-017/附件06专项监控标签组）', '', '', '', '', '', '', ''])
ws.append(['专项', '监控周', '对比周', '周环比', '占有效工单比(周/对比)', '10月月度计数', '10月周均折算', '说明'])
for c in ws[ws.max_row]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
SP = D['special']
for g, name, note in [('leak', '渗漏漏尿', 'NB-DB02事件发酵期；环比+178.5%，占工单比8.6%→11.1%明显上升'),
                      ('ontime_issue', '妥投时效', '大促妥投压力；环比+110.1%，占工单比基本持平（11.3%→11.0%）'),
                      ('refund_progress', '退货退款进度', '大促退货前瞻；环比+120.3%，占工单比基本持平（15.1%→15.4%）')]:
    w, p = SP['win'][g]['n'], SP['prev'][g]['n']
    ws.append([name, w, p, chg(w, p),
               f"{w/tk_w['valid_n']*100:.1f}%/{p/tk_p['valid_n']*100:.1f}%",
               D['oct_special'][g], round(D['oct_special'][g] / 31 * 7, 1), note])
    for c in ws[ws.max_row]:
        c.border = THIN; c.alignment = WRAP
for j, w in enumerate([10, 10, 14, 18, 22, 14, 16, 14, 14, 14, 50], 1):
    ws.column_dimensions[chr(64 + j)].width = w
ws.append([])
ws.append(['备注', '判定严格按附件06"监控阈值"T-01~T-10执行；NPS周样本约200波动容忍±5（K-006备注）；CSAT两来源分别判定均正常。'])

# ============ Sheet6 口径说明 ============
ws = wb.create_sheet('口径说明')
ws.append(['项目', '口径'])
for n in [
    '统计窗口：监控周2025-11-08~11-14、对比周2025-11-01~11-07（UTC自然日）；工单创建时间按渠道时区换算UTC（MercadoLibre=UTC-6+6h）后过滤；订单按下单时间、退货按申请日期、调查/评价按日期字段过滤。',
    '有效工单=剔除"是否测试单=是"与"是否垃圾邮件=是"；时间戳倒置记录计入工单总量但不计入FRT/解决时长。',
    'FRT=首次人工响应-创建（小时），渠道上报FRT字段单位混用不采用；达标率按各渠道SLA（8/12/24h）判定。',
    '解决时长仅统计状态=已解决工单；已关闭=超时自动关闭不计入。',
    'NPS有效样本=评分0-10整数且同一客户ID保留首次提交；周样本量约200，环比波动容忍±5分。',
    'CSAT分来源统计不混合；同一(来源,关联单号)去重保留最新。',
    '准时妥投率分母=已妥投订单（下单窗口）；运输中701单、已取消140单不计入；监控周尾段(11-11后)下单订单多仍在运输中，妥投率分母偏向周初订单，存在右截断——本周妥投率为下限估计。',
    '妥投异常率分母=已妥投+签收异常；签收异常=已送达但破损/丢件/短少。',
    '退货率=申请日期∈窗口的"退货退款"且状态≠已拒绝去重订单数/窗口下单订单数；换货、仅退款不计入；退款金额=状态已完成按币种×汇率折CNY。',
    '退货指标存在"妥投→申请"3~25天滞后：本周申请主要对应此前妥投订单，大促退货高峰预计滞后1~3周在指标中体现，环比下降不代表风险解除。',
    '专项监控按附件06专项监控标签组判定；渗漏漏尿专项对应NB-DB02事件（10-18起发酵），周环比+178.5%触发T-09预警。',
    '10月基线为已发布月报聚合值，量级为月度；周量≈月量/4.4，率值可直接对比，量值对比以周环比为主。',
]:
    ws.append(['', n])
for j, w in enumerate([8, 120], 1):
    ws.column_dimensions[chr(64 + j)].width = w

wb.save(OUT)
print('saved', OUT)
