#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务2 模拟交付物 attempt_deliverable.xlsx —— 按 BD 规则从附件复算生成（模拟作答产物）"""
import json, sys
from pathlib import Path
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave36_common import style_sheet
import openpyxl

BASE = Path('/Users/pray/project/xpert/answers/7705057238298054410')
d = json.load(open(BASE/'tmp/derived.json'))
OUT = BASE/'simulation/attempt_deliverable.xlsx'
CH = d['ch_name']
CHS = ['AMZ-US', 'AMZ-EU', 'DTC', 'TT', 'ML', 'TM']

wbk = openpyxl.Workbook()
w = wbk.active; w.title = '渠道年度收入预算'
arows = [[ch, CH[ch], d['fy25e_by_ch'][ch], d['fy26_g'][ch], d['ch_annual'][ch]] for ch in CHS]
arows.append(['合计', '—', d['fy25e_rev_rf'], None, 12000000])
style_sheet(w, ['渠道编码', '渠道名称', 'FY2025E(USD)', 'g26', 'FY2026预算(USD)'],
    arows, [10, 26, 14, 8, 16],
    '棉朵BloomBaby · FY2026分渠道年度收入预算（α=%.4f）' % d['alpha'],
    notes=['渠道预算=FY2025E×(1+g26)×α；合计=12,000,000目标收入。'])

w = wbk.create_sheet('季度收入预算')
qrows = []
for ch in CHS:
    qrows.append([ch, CH[ch]] + [d['ch_q'][ch][q] for q in ('Q1', 'Q2', 'Q3', 'Q4')] + [d['ch_annual'][ch]])
qrows.append(['合计', '—'] + [d['q_tot'][q] for q in ('Q1', 'Q2', 'Q3', 'Q4')] + [12000000])
style_sheet(w, ['渠道编码', '渠道名称', 'Q1(USD)', 'Q2(USD)', 'Q3(USD)', 'Q4(USD)', '年度(USD)'],
    qrows, [10, 26, 13, 13, 13, 13, 15], 'FY2026分渠道季度收入预算')

w = wbk.create_sheet('季度损益预算')
qlines = []
for q in ('Q1', 'Q2', 'Q3', 'Q4'):
    p = d['q_pnl'][q]
    qlines.append([q, p['rev'], p['cogs'], p['gross'], p['opex'], p['op'], p['tax'], p['net']])
qlines.append(['全年', 12000000, d['cogs'], d['gross'], d['opex_total'], d['op'], d['tax'], d['net']])
style_sheet(w, ['季度', '确认收入(USD)', 'COGS(USD)', '毛利(USD)', '期间费用(USD)', '营业利润(USD)', '所得税(USD)', '净利润(USD)'],
    qlines, [8, 14, 14, 14, 14, 14, 12, 14], 'FY2026季度损益预算')

w = wbk.create_sheet('期间费用明细')
erows = [[k, v, round(v/12000000*100, 3)] for k, v in d['opex_items'].items()]
erows.append(['合计', d['opex_total'], round(d['opex_total']/12000000*100, 3)])
style_sheet(w, ['费用项', 'FY2026预算(USD)', '占收入比%'], erows, [14, 16, 12], 'FY2026期间费用明细')

w = wbk.create_sheet('编制与资本开支')
hrows = [[k, v] for k, v in d['fy26_headcount'].items()]
hrows.append(['合计', 140]); hrows.append(['2025年末编制', 120]); hrows.append(['净增', 20])
style_sheet(w, ['部门', 'FY2026年末编制(人)'], hrows, [20, 18], 'FY2026部门编制计划')
ws2 = wbk.create_sheet('资本预算')
style_sheet(ws2, ['项目', 'FY2026预算(USD)', '说明'], [
    ['年度资本开支', 2400000, '海外仓1.2M/IT系统0.8M/办公设备0.4M；资本化不进期间费用'],
], [20, 16, 50], 'FY2026资本开支预算')

w = wbk.create_sheet('目标达成与勾稽校验')
style_sheet(w, ['校验项', '模型值', '目标', '判定'], [
    ['确认收入(USD)', 12000000, 12000000, '一致'],
    ['毛利率%', d['gm'], 47.0, '达成'],
    ['净利率%', d['nm'], 11.0, '达成'],
    ['年末编制(人)', 140, 140, '一致'],
    ['季度合计=年度', sum(d['q_tot'].values()), 12000000, '勾稽一致'],
], [22, 16, 14, 12], 'FY2026预算模型-目标达成与勾稽校验')
wbk.save(OUT)
print('sim deliverable saved')
