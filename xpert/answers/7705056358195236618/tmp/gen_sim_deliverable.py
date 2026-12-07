#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务1 模拟交付物 attempt_deliverable.xlsx —— 按 RF 规则从附件复算生成（模拟作答产物）"""
import json, sys
from pathlib import Path
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave36_common import style_sheet
import openpyxl

BASE = Path('/Users/pray/project/xpert/answers/7705056358195236618')
d = json.load(open(BASE/'tmp/derived.json'))
OUT = BASE/'simulation/attempt_deliverable.xlsx'
CH = d['ch_name']

wbk = openpyxl.Workbook()
w = wbk.active; w.title = '月度收入预测明细'
mrows = []
for ch in ['AMZ-US', 'AMZ-EU', 'DTC', 'TT', 'ML', 'TM']:
    for m in range(1, 13):
        mo = f'2025-{m:02d}'
        mrows.append([ch, CH[ch], mo, d['forecast'][ch][mo], '实际' if m <= 10 else '预测'])
style_sheet(w, ['渠道编码', '渠道名称', '月份', '确认收入(USD)', '数据性质'],
    mrows, [10, 26, 10, 14, 10],
    '棉朵BloomBaby · FY2025滚动经营预测-月度收入明细（2025-11版）',
    notes=['1-10月=实际、11-12月=预测（RF-01）；USD确认收入口径。'])

w = wbk.create_sheet('季度汇总')
qrows = []
for ch in ['AMZ-US', 'AMZ-EU', 'DTC', 'TT', 'ML', 'TM']:
    qrows.append([ch, CH[ch]] + [d['ch_q_fc'][ch][q] for q in ('Q1', 'Q2', 'Q3', 'Q4')] + [d['fy25e_by_ch'][ch]])
qrows.append(['合计', '—'] + [d['q_fc'][q] for q in ('Q1', 'Q2', 'Q3', 'Q4')] + [d['fy25e_rev']])
style_sheet(w, ['渠道编码', '渠道名称', 'Q1(USD)', 'Q2(USD)', 'Q3(USD)', 'Q4(USD)', 'FY2025E(USD)'],
    qrows, [10, 26, 13, 13, 13, 13, 15], 'FY2025滚动预测-季度与年度收入汇总')

w = wbk.create_sheet('FY2025E损益预测')
p = d['fy25e_pnl']
style_sheet(w, ['损益项目', 'FY2025E(USD)', '说明'],
    [['确认收入', p['rev'], 'Q1-Q3实际+Q4E'],
     ['营业成本COGS', p['cogs'], 'Q1-Q3实际+Q4E(54%)'],
     ['毛利', p['gross'], '收入-COGS'],
     ['毛利率%', p['gm'], '毛利÷收入'],
     ['期间费用', p['opex'], 'Q1-Q3实际+Q4E(33.5%)'],
     ['营业利润', p['op'], '毛利-期间费用'],
     ['所得税', p['tax'], 'Q1-Q3实际+Q4E(15%)'],
     ['净利润', p['net'], '营业利润-所得税'],
     ['净利率%', p['nm'], '净利÷收入']],
    [16, 16, 30], 'FY2025滚动预测-全年损益预测（Q1-Q3实际+Q4E）')

w = wbk.create_sheet('预算差异分析')
prows = []
for ch in ['AMZ-US', 'AMZ-EU', 'DTC', 'TT', 'ML', 'TM']:
    b = d['bud_vs'][ch]
    prows.append([ch, CH[ch], b['budget'], b['fc'], b['diff'], b['pct']])
t = d['bud_vs_total']
prows.append(['合计', '—', t['budget'], t['fc'], t['diff'], t['pct']])
style_sheet(w, ['渠道编码', '渠道名称', 'FY2025预算(USD)', 'FY2025E预测(USD)', '差异额(USD)', '差异率%(分母=预算)'],
    prows, [10, 26, 16, 16, 14, 18], 'FY2025E vs FY2025预算-分渠道差异')

w = wbk.create_sheet('预测假设')
style_sheet(w, ['项目', '内容'], [
    ['基准日', '2025-11-01'],
    ['11月预测', '快照实际(1-7日)+10月实际×23/31×(1+g11_ch)'],
    ['12月预测', '11月预测×(1+g12_ch)'],
    ['Q4E损益', 'COGS54%/期间费用33.5%/税率15%'],
    ['风险', '双11期间或偏离外推；快照样本量小；Q4费率假设'],
], [16, 80], '预测假设与口径说明')
wbk.save(OUT)
print('sim deliverable saved')
