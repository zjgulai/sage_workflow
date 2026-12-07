#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""deliverables/2025年10月客户体验指标月报.xlsx"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

D = json.load(open('/Users/pray/project/xpert/answers/7705056565636173608/tmp/derived_oct.json'))
OUT = '/Users/pray/project/xpert/answers/7705056565636173608/deliverables/2025年10月客户体验指标月报.xlsx'
O = D['oct']; S = D['sep']

HDR_FILL = PatternFill('solid', fgColor='305496')
HDR_FONT = Font(bold=True, color='FFFFFF', size=11)
TITLE_FONT = Font(bold=True, size=14)
THIN = Border(*[Side(style='thin', color='B0B0B0')] * 4)
WRAP = Alignment(wrap_text=True, vertical='top')
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)

def pct_chg(cur, prev):
    if prev in (None, 0): return '—'
    return f'{(cur - prev) / prev * 100:+.1f}%'

def pp(cur, prev):
    if cur is None or prev is None: return '—'
    return f'{(cur - prev) * 100:+.1f}pct' if abs(cur) <= 1.5 else f'{cur - prev:+.1f}pct'

wb = Workbook()

# ============ Sheet1 指标总览 ============
ws = wb.active; ws.title = '指标总览'
ws.append(['棉朵BloomBaby · 2025年10月客户体验指标月报（UTC口径，数据来源附件01-06）'])
ws['A1'].font = TITLE_FONT
ws.append(['指标', '2025-10本期值', '单位', '2025-09基线', '环比', '口径/备注'])
for c in ws[2]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN

tk, od, rt = O['tickets'], O['orders'], O['returns']
tk_s, od_s, rt_s = S['tickets'], S['orders'], S['returns']
rows = [
 ['有效工单量', tk['valid_n'], '单', tk_s['valid_n'], pct_chg(tk['valid_n'], tk_s['valid_n']), '剔除测试单/垃圾邮件；MELI时间戳+6h换算UTC'],
 ['FRT均值', round(tk['frt_mean'], 2), '小时', round(tk_s['frt_mean'], 2), pct_chg(tk['frt_mean'], tk_s['frt_mean']), 'n=%d；首次人工响应-创建' % tk['frt_n']],
 ['FRT中位数', round(tk['frt_med'], 2), '小时', round(tk_s['frt_med'], 2), pct_chg(tk['frt_med'], tk_s['frt_med']), ''],
 ['FRT P90', round(tk['frt_p90'], 2), '小时', round(tk_s['frt_p90'], 2), pct_chg(tk['frt_p90'], tk_s['frt_p90']), ''],
 ['首次响应达标率', round(tk['sla_rate'] * 100, 1), '%', round(tk_s['sla_rate'] * 100, 1), pp(tk['sla_rate'], tk_s['sla_rate']), 'FRT≤各渠道SLA；最低Amazon DE 91.9%'],
 ['解决时长均值', round(tk['res_mean'], 2), '小时', round(tk_s['res_mean'], 2), pct_chg(tk['res_mean'], tk_s['res_mean']), '仅已解决;n=%d' % tk['res_n']],
 ['解决时长中位数', round(tk['res_med'], 2), '小时', round(tk_s['res_med'], 2), pct_chg(tk['res_med'], tk_s['res_med']), ''],
 ['工单解决率', round(tk['resolve_rate'] * 100, 1), '%', round(tk_s['resolve_rate'] * 100, 1), pp(tk['resolve_rate'], tk_s['resolve_rate']), '已解决/有效工单'],
 ['NPS', O['nps']['nps'], '分', S['nps']['nps'], f"{O['nps']['nps'] - S['nps']['nps']:+d}分", 'n=%d；Promoters %.1f%%/Detractors %.1f%%' % (O['nps']['n'], O['nps']['p_pct']*100, O['nps']['d_pct']*100)],
 ['客服CSAT(工单回访)', round(O['csat']['工单结案回访']['mean'], 3), '分/5', round(S['csat']['工单结案回访']['mean'], 3), pct_chg(O['csat']['工单结案回访']['mean'], S['csat']['工单结案回访']['mean']), 'n=%d' % O['csat']['工单结案回访']['n']],
 ['妥投回访满意度', round(O['csat']['妥投回访']['mean'], 3), '分/5', round(S['csat']['妥投回访']['mean'], 3), pct_chg(O['csat']['妥投回访']['mean'], S['csat']['妥投回访']['mean']), 'n=%d' % O['csat']['妥投回访']['n']],
 ['准时妥投率', round(od['ontime_rate'] * 100, 2), '%', round(od_s['ontime_rate'] * 100, 2), pp(od['ontime_rate'], od_s['ontime_rate']), '已妥投%d单中按时%d单；ML-MX时效×24换算' % (od['n_delivered'], od['n_ontime'])],
 ['妥投异常率', round(od['abn_rate'] * 100, 2), '%', round(od_s['abn_rate'] * 100, 2), pp(od['abn_rate'], od_s['abn_rate']), '签收异常%d单' % od['n_abn']],
 ['退货率', round(rt['ret_rate'] * 100, 2), '%', round(rt_s['ret_rate'] * 100, 2), pp(rt['ret_rate'], rt_s['ret_rate']), '申请日口径；9月基线左截断偏低，队列口径9月5.54%/10月5.34%'],
 ['换货率', round(rt['swap_rate'] * 100, 2), '%', round(rt_s['swap_rate'] * 100, 2), pp(rt['swap_rate'], rt_s['swap_rate']), '同上；队列口径9月3.90%/10月4.13%'],
 ['仅退款订单', rt['rf_orders'], '单', rt_s['rf_orders'], pct_chg(rt['rf_orders'], rt_s['rf_orders']), '不计入退货率'],
 ['退款金额', f"{rt['refund_cny']:,}", 'CNY元', f"{rt_s['refund_cny']:,}", pct_chg(rt['refund_cny'], rt_s['refund_cny']), '状态=已完成;币种×汇率折CNY'],
]
for r in rows:
    ws.append(r)
    for c in ws[ws.max_row]:
        c.border = THIN; c.alignment = WRAP
for j, w in enumerate([22, 14, 10, 14, 12, 60], 1):
    ws.column_dimensions[chr(64 + j)].width = w

# ============ Sheet2 分渠道明细 ============
ws = wb.create_sheet('分渠道明细')
ws.append(['渠道', '有效工单', 'FRT均值h', 'FRT中位h', '首响达标率%', '解决率%', '解决时长均值h',
           '订单量', '已妥投', '准时妥投率%', '妥投异常率%', '退货率%', '换货率%'])
for c in ws[1]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
CH_ORDER = ['Amazon US', 'Amazon DE', 'Amazon UK', 'TikTok Shop US', 'TikTok Shop UK',
            'MercadoLibre MX', 'Shopify US', 'Shopify EU']
for ch in CH_ORDER:
    t = D['ch_ticket'][ch]; o = D['ch_order'][ch]; rr = D['ch_ret'][ch]
    ws.append([ch, t['valid_n'], round(t['frt_mean'], 2), round(t['frt_med'], 2),
               round(t['sla_rate'] * 100, 1), round(t['resolve_rate'] * 100, 1), round(t['res_mean'], 2),
               o['n_orders'], o['n_delivered'], round(o['ontime_rate'] * 100, 2), round(o['abn_rate'] * 100, 2),
               rr['ret_rate'], rr['swap_rate']])
    for c in ws[ws.max_row]:
        c.border = THIN
for j, w in enumerate([18, 10, 11, 11, 12, 10, 14, 10, 10, 12, 12, 10, 10], 1):
    ws.column_dimensions[chr(64 + j)].width = w
ws.append([])
ws.append(['备注', '首响达标率按各渠道SLA判定（AMZ系12h/TT系8h/ML-MX24h/SF系12h）；准时妥投率分母=已妥投订单；退货/换货率分母=该渠道10月订单总数。'])

# ============ Sheet3 分品类明细 ============
ws = wb.create_sheet('分品类明细')
ws.append(['品类', '退货申请行数', '退货订单', '退货率%', '换货订单', '换货率%', '仅退款订单', '退款金额CNY'])
for c in ws[1]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
for cat in sorted(D['cat_ret'].keys()):
    m = D['cat_ret'][cat]
    ws.append([cat, m['n_rows'], m['ret_orders'], round(m['ret_rate'] * 100, 2),
               m['swap_orders'], round(m['swap_rate'] * 100, 2), m['rf_orders'], m['refund_cny']])
    for c in ws[ws.max_row]:
        c.border = THIN
for j, w in enumerate([10, 14, 10, 10, 10, 10, 12, 14], 1):
    ws.column_dimensions[chr(64 + j)].width = w
ws.append([])
ws.append(['备注', '品类=订单/退货记录一级类目字段；退货率分母=该品类10月订单总数（申请日口径）。'])

# ============ Sheet4 周度趋势 ============
ws = wb.create_sheet('周度趋势')
ws.append(['ISO周', '覆盖区间', '有效工单', 'FRT均值h', '首响达标率%', '订单量', '准时妥投率%'])
for c in ws[1]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
WL = {'W40': '09-29~10-05', 'W41': '10-06~10-12', 'W42': '10-13~10-19',
      'W43': '10-20~10-26', 'W44': '10-27~11-02'}
for w in sorted(D['week_tk'].keys()):
    t = D['week_tk'][w]; o = D['week_od'].get(w, {})
    ws.append([w, WL.get(w, ''), t['valid_n'], round(t['frt_mean'], 2),
               round(t['sla_rate'] * 100, 1), o.get('n_orders', ''),
               round(o['ontime_rate'] * 100, 2) if o.get('ontime_rate') is not None else ''])
    for c in ws[ws.max_row]:
        c.border = THIN
for j, w in enumerate([8, 16, 10, 11, 12, 10, 14], 1):
    ws.column_dimensions[chr(64 + j)].width = w
ws.append([])
ws.append(['备注', 'W40/W44为跨月周（10月内部分桶仅含10月记录）；W43为10-18起NB-DB02渗漏事件发酵周，FRT与达标率恶化。'])

# ============ Sheet5 口径说明 ============
ws = wb.create_sheet('口径说明')
ws.append(['项目', '口径'])
notes = [
    '统计窗口：2025-10-01~10-31 UTC自然日；ML-MX工单时间戳UTC-6已+6h换算。',
    '有效工单=剔除测试单/垃圾邮件；时间戳倒置计入总量不计入时效。',
    'FRT分母=有首响且时间戳正常的有效工单；渠道上报FRT单位混用未采用。',
    '首响达标率按各渠道SLA（AMZ 12h/TT 8h/ML-MX 24h/SF 12h）。',
    '解决时长仅已解决工单；已关闭=超时自动关闭不计入。',
    'NPS有效样本=0-10整数评分，同一客户ID保留首次提交。',
    'CSAT分来源（工单结案回访/妥投回访）统计不混合；同一(来源,关联单号)去重保留最新。',
    '准时妥投率分母=已妥投订单；ML-MX时效"天"×24换算小时；运输中/已取消/签收异常不计入。',
    '妥投异常率=签收异常/(已妥投+签收异常)。',
    '退货率=类型"退货退款"且状态≠已拒绝的去重订单/10月订单总数；换货、仅退款口径见K-011/K-012。',
    '退款金额=状态"已完成"实际退款金额按币种×汇率折CNY（USD7.10/EUR0.91/GBP1.27/MXN17.32）。',
    '退货类指标环比注意：9月基线受"妥投→申请"滞后与窗口左截断影响偏低；妥投队列口径9月退货率5.54%、10月5.34%，换货率9月3.90%、10月4.13%。',
]
for n in notes:
    ws.append(['', n])
for j, w in enumerate([8, 110], 1):
    ws.column_dimensions[chr(64 + j)].width = w

wb.save(OUT)
print('saved', OUT)
