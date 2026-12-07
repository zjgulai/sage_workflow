#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""deliverables/2025年10月客户体验问题分类统计与归属分析.xlsx"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

D = json.load(open('/Users/pray/project/xpert/answers/7705056562822024979/tmp/derived_cls.json'))
OUT = '/Users/pray/project/xpert/answers/7705056562822024979/deliverables/2025年10月客户体验问题分类统计与归属分析.xlsx'
TOT = D['meta']['tot_oct']; TOT_S = D['meta']['tot_sep']

HDR_FILL = PatternFill('solid', fgColor='305496')
HDR_FONT = Font(bold=True, color='FFFFFF', size=11)
TITLE_FONT = Font(bold=True, size=14)
THIN = Border(*[Side(style='thin', color='B0B0B0')] * 4)
WRAP = Alignment(wrap_text=True, vertical='top')
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
L1S = ['物流配送', '商品质量', '退换货售后', '商品咨询', '账号与支付', '促销与价格', '其他']

def mom(cur, prev):
    if not prev: return '—'
    return f'{(cur - prev) / prev * 100:+.1f}%'

wb = Workbook()

# ============ Sheet1 分类总览(L1) ============
ws = wb.active; ws.title = '分类总览L1'
ws.append(['棉朵BloomBaby · 2025年10月客户体验问题分类统计（有效工单+星级≤3评论，UTC口径）'])
ws['A1'].font = TITLE_FONT
ws.append(['一级分类(L1)', '工单数', '评论数', '合计', '占比%', '9月合计', '环比', '归属部门数'])
for c in ws[2]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
for l1 in L1S:
    o = D['l1'][l1]['oct']; s = D['l1'][l1]['sep']
    depts = len({v['dept'] for k, v in D['l2'].items() if k.startswith(l1 + '|')})
    ws.append([l1, o['ticket'], o['review'], o['total'],
               round(o['total'] / TOT * 100, 1), s['total'], mom(o['total'], s['total']), depts])
    for c in ws[ws.max_row]:
        c.border = THIN; c.alignment = WRAP
ws.append(['合计', D['meta']['oct']['ticket_valid'], D['meta']['oct']['review_valid'], TOT, 100.0, TOT_S,
           mom(TOT, TOT_S), ''])
for c in ws[ws.max_row]:
    c.font = Font(bold=True); c.border = THIN
for j, w in enumerate([14, 10, 10, 10, 10, 12, 10, 12], 1):
    ws.column_dimensions[chr(64 + j)].width = w
ws.append([])
ws.append(['备注', '问题总量=有效工单(剔除测试单/垃圾邮件)+星级≤3有效评论；占比=该L1计数/10月问题总量%d。' % TOT])

# ============ Sheet2 分类明细(L2) ============
ws = wb.create_sheet('分类明细L2')
ws.append(['一级分类(L1)', '二级分类(L2)', '工单数', '评论数', '合计', '占比%', '9月合计', '环比', '归属部门'])
for c in ws[1]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
for k in sorted(D['l2'].keys(), key=lambda k: -D['l2'][k]['total']):
    v = D['l2'][k]; l1, l2 = k.split('|')
    ws.append([l1, l2, v['ticket'], v['review'], v['total'],
               round(v['total'] / TOT * 100, 1), v['sep_total'], mom(v['total'], v['sep_total']), v['dept']])
    for c in ws[ws.max_row]:
        c.border = THIN; c.alignment = WRAP
for j, w in enumerate([12, 16, 9, 9, 9, 9, 10, 9, 16], 1):
    ws.column_dimensions[chr(64 + j)].width = w
ws.append([])
ws.append(['备注', '工单按"问题分类_标签"映射、评论按"标题+正文"关键词规则判定至L1/L2（口径见附件03）；占比=该L2计数/10月问题总量%d。' % TOT])

# ============ Sheet3 渠道×L1 ============
ws = wb.create_sheet('渠道xL1')
ws.append(['渠道'] + L1S + ['合计'])
for c in ws[1]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
CHS = ['Amazon US', 'Amazon DE', 'Amazon UK', 'TikTok Shop US', 'TikTok Shop UK',
       'MercadoLibre MX', 'Shopify US', 'Shopify EU']
for ch in CHS:
    row = [ch] + [D['ch_l1'][ch][l1] for l1 in L1S]
    row.append(sum(row[1:]))
    ws.append(row)
    for c in ws[ws.max_row]:
        c.border = THIN
ws.append(['合计'] + [sum(D['ch_l1'][ch][l1] for ch in CHS) for l1 in L1S] + [TOT])
for c in ws[ws.max_row]:
    c.font = Font(bold=True); c.border = THIN
for j, w in enumerate([18] + [11] * 8, 1):
    ws.column_dimensions[chr(64 + j)].width = w
ws.append([])
ws.append(['备注', '渠道×L1计数=该渠道有效工单+有效问题评论合计；Amazon DE"其他"偏高系该渠道客服标签缺失率较高（归入其他-其他）。'])

# ============ Sheet4 品类xL1 ============
ws = wb.create_sheet('品类xL1')
ws.append(['品类'] + L1S + ['合计'])
for c in ws[1]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
cats = sorted(D['cat_l1'].keys(), key=lambda c: -sum(D['cat_l1'][c].values()))
for cat in cats:
    row = [cat] + [D['cat_l1'][cat][l1] for l1 in L1S]
    row.append(sum(row[1:]))
    ws.append(row)
    for c in ws[ws.max_row]:
        c.border = THIN
ws.append(['合计'] + [sum(D['cat_l1'][cat][l1] for cat in cats) for l1 in L1S] + [TOT])
for c in ws[ws.max_row]:
    c.font = Font(bold=True); c.border = THIN
for j, w in enumerate([10] + [11] * 8, 1):
    ws.column_dimensions[chr(64 + j)].width = w
ws.append([])
ws.append(['备注', '品类=评论"品类"字段与工单"商品品类"字段（一级类目）；"—"行为未关联具体SKU的非商品问题（账号/支付/促销/其他）及未标注品类的商品问题。'])

# ============ Sheet5 重点问题清单 ============
ws = wb.create_sheet('重点问题清单')
ws.append(['排名', '二级分类(L2)', '一级分类', '合计', '占比%', '环比', '工单/评论', '归属部门', '建议关注点'])
for c in ws[1]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
ADVICE = {
    '配送时效': '双11前妥投时效承压，排查承运商与仓配瓶颈',
    '退货退款进度': '退款时效SLA监控，减少进度类重复咨询',
    '包裹异常': '破损/丢件/短少赔付流程与包装强化',
    '渗漏漏尿': 'NB-DB02渗漏事件专项：品控排查+详情页/包装整改',
    '规格尺寸': '尺码参数页面优化与客服话术更新',
    '换货': '换货流程自助化，减少人工介入',
    '功能缺陷': '高退货品类功能抽检与质保政策',
    '使用方法': '说明书/视频教程内容补齐',
}
top = sorted(D['l2'].items(), key=lambda x: -x[1]['total'])[:10]
for i, (k, v) in enumerate(top, 1):
    l1, l2 = k.split('|')
    ws.append([i, l2, l1, v['total'], round(v['total'] / TOT * 100, 1),
               mom(v['total'], v['sep_total']), f"{v['ticket']}/{v['review']}",
               v['dept'], ADVICE.get(l2, '纳入月度CX例会跟踪')])
    for c in ws[ws.max_row]:
        c.border = THIN; c.alignment = WRAP
for j, w in enumerate([6, 18, 10, 8, 8, 8, 12, 16, 40], 1):
    ws.column_dimensions[chr(64 + j)].width = w

# ============ Sheet6 口径说明 ============
ws = wb.create_sheet('口径说明')
ws.append(['项目', '口径'])
for n in [
    '统计窗口：2025-10-01~10-31；工单创建时间按渠道时区换算UTC（MercadoLibre=UTC-6+6h）后过滤；评论按日期字段过滤。',
    '有效工单=剔除"是否测试单=是"与"是否垃圾邮件=是"；有效评论=星级1-5整数且≤3。',
    '问题总量=有效工单数+有效问题评论数（10月=4,692+821=5,513）；两来源分别统计不重复计数。',
    '工单分类=按"问题分类_标签"查附件03映射表；评论分类=按"标题+正文"按附件03关键词规则序号顺序先命中先判定。',
    '每条反馈只归入一个L1/L2；标签缺失/关键词未命中归入"其他-其他"。',
    '占比=该分类计数/10月问题总量；环比=2025-09同口径分类计数（附件04基线）。',
    '部门负载=归属该部门L2的工单+评论合计；部门映射见附件03"分类标准"表。',
    '10-18起NB-DB02夜用纸尿裤渗漏差评潮：商品质量-渗漏漏尿环比+56.8%，为当月最大结构性变化。',
]:
    ws.append(['', n])
for j, w in enumerate([8, 120], 1):
    ws.column_dimensions[chr(64 + j)].width = w

wb.save(OUT)
print('saved', OUT)
