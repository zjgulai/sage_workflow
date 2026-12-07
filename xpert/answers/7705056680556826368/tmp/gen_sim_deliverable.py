#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务4 模拟交付物 attempt_deliverable.xlsx —— 按PA规则从附件口径复算生成（模拟作答产物）"""
import json
from pathlib import Path
import sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave36_common import style_sheet
import openpyxl

BASE = Path('/Users/pray/project/xpert/answers/7705056680556826368')
d = json.load(open(BASE / 'tmp' / 'derived.json'))
OUT = BASE / 'simulation' / 'attempt_deliverable.xlsx'
configs = d['configs']

wbk = openpyxl.Workbook()
w = wbk.active; w.title = '渠道属性配置表'
rows = []
for c in configs:
    rows.append([c['sku'], c['ch'], c['cat'][0] if c['cat'] else '—',
                 c['title'], c['bnum'], c['img'], c['wt'], c['wt_unit'],
                 c['vol'], c['vol_unit'], c['price'], c['ccy'], c['map_local'],
                 c['cert'], c['video'], '；'.join(v[0] for v in c['viol']) or '—', c['status']])
style_sheet(w,
    ['SKU编码', '渠道', '类目ID', '标题', 'Bullet条数', '图片数', '重量', '重量单位',
     '体积', '体积单位', '渠道价', '币种', 'MAP底价', '认证', '视频', '违规规则', '状态'],
    rows, [9, 8, 10, 24, 9, 8, 10, 8, 10, 8, 10, 6, 10, 20, 6, 12, 8],
    'Q4上架批次渠道属性配置表（模拟作答）')

w = wbk.create_sheet('校验结果汇总')
agg = {}
for c in configs:
    agg.setdefault(c['ch'], {'通过': 0, '待补': 0, '阻断': 0})
    agg[c['ch']][c['status']] += 1
rows = [[ch, v['通过'], v['待补'], v['阻断'], v['通过'] + v['待补'] + v['阻断']]
        for ch, v in agg.items()]
rows.append(['合计', d['n_pass'], d['n_pend'], d['n_block'], d['pair_count']])
style_sheet(w, ['渠道', '通过', '待补', '阻断', '对数'], rows, [10, 8, 8, 8, 8],
            '校验结果汇总（模拟作答）')

w = wbk.create_sheet('异常清单')
rows = [[e['sku'], e['ch'], e['status'], '；'.join(f'{r}:{dd}' for r, dd in e['viol'])]
        for e in d['exceptions']]
style_sheet(w, ['SKU', '渠道', '状态', '违规明细'], rows, [10, 8, 8, 80], '异常清单（模拟作答）')
wbk.save(OUT)
print('sim deliverable saved, rows=', len(rows))
