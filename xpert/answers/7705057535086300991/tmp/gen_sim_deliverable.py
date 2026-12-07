#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务3 模拟交付物 attempt_deliverable.xlsx —— 按 CK 规则从附件复算生成（模拟作答产物）"""
import json
from pathlib import Path
import sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave36_common import style_sheet
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/answers/7705057535086300991/tmp')
import importlib.util
spec = importlib.util.spec_from_file_location('bd', '/Users/pray/project/xpert/answers/7705057535086300991/tmp/build_data.py')
# 不重跑 build_data（会重写附件）；直接从 derived.json 读 checks
BASE = Path('/Users/pray/project/xpert/answers/7705057535086300991')
d = json.load(open(BASE/'tmp/derived.json'))
OUT = BASE/'simulation/attempt_deliverable.xlsx'
checks = d['checks']

wbk = openpyxl.Workbook()
w = wbk.active; w.title = '勾稽检查总览'
overview = []
for c in checks:
    fails = [r for r in c['results'] if r['verdict'] == '不通过']
    overview.append([c['id'], c['name'], len(c['results']), len(fails),
                     '通过' if not fails else '不通过'])
style_sheet(w, ['规则编号', '规则名称', '校验项数', '不通过项数', '结论'],
    overview, [10, 30, 10, 12, 10], 'FY2026预算勾稽检查报告-检查总览（模拟作答）')

w = wbk.create_sheet('差异明细')
drows = []
for c in checks:
    for r in c['results']:
        if r['verdict'] == '不通过':
            label = r.get('channel') or r.get('column') or r.get('row') or r.get('line') or r.get('item') or ''
            drows.append([c['id'], c['name'], label, r.get('diff'),
                          r.get('expected', r.get('q_sum', r.get('value', ''))),
                          r.get('actual', r.get('annual', r.get('total_row', '')))])
style_sheet(w, ['规则编号', '规则名称', '差异位置', '差异额', '应为值', '实际值'],
    drows, [10, 26, 24, 14, 16, 16], '勾稽差异明细（不通过项）')

w = wbk.create_sheet('根因分析')
style_sheet(w, ['根因编号', '关联规则', '更正建议'], [
    ['R1', 'CK-01/CK-03', 'DTC Q3更正为468,659.30'],
    ['R2', 'CK-05', 'TM占比更正为12.79%'],
    ['R3', 'CK-06/CK-07', 'Q2期间费用更正为947,377.23'],
    ['R4', 'CK-06/CK-07', '全年所得税更正为233,296.02'],
    ['R5', 'CK-08', '广告营销更正为900,000'],
    ['R6', 'CK-09/CK-10', '海外运营中心编制更正为44人'],
], [10, 14, 60], '勾稽差异根因分析（模拟作答）')

w = wbk.create_sheet('复核结论')
style_sheet(w, ['项目', '内容'], [
    ['检查结果', '49个校验项中12项不通过，涉及8条规则'],
    ['结论', '不通过，退回财务部更正6处录入错误后重新提交'],
    ['复核日期', '2025-11-01'],
], [14, 80], '勾稽检查复核结论（模拟作答）')
wbk.save(OUT)
print('sim deliverable saved')
