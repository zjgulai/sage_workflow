#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务1 模拟交付物 attempt_deliverable.xlsx —— 按 RI 规则从附件复算生成"""
import json, sys
from pathlib import Path
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave36_common import style_sheet
import openpyxl

BASE = Path('/Users/pray/project/xpert/answers/7705056920055172879')
d = json.load(open(BASE/'tmp/derived.json'))
reg = d['register']
FAC_NAME = {'HZ':'杭州中心仓','MX':'墨西哥海外仓','SH':'上海体验店','CD':'成都体验店'}
SEV_NAME = {'S1':'致命','S2':'严重','S3':'一般','S4':'轻微'}
SIT_DESC = {}
import wave91_common as W
for k,v in W.SITUATIONS.items(): SIT_DESC[k]=v[0]
OUT = BASE/'simulation/attempt_deliverable.xlsx'

wbk = openpyxl.Workbook()
w = wbk.active; w.title = '缺陷登记明细'
hdr = ['缺陷编号','设施','设施名称','检查类别','检查项','检查区域','情形码','情形描述','严重度','严重度名称','客观描述','照片编号','检查日期','重复缺陷','命中历史编号','优先整改']
drows = [[x['no'], x['fac'], FAC_NAME[x['fac']], x['cat'], x['item_name'], x['zone'],
          x['sit'], SIT_DESC[x['sit']], x['sev'], SEV_NAME[x['sev']], x['desc'],
          x.get('photo',''), x['date'], '是' if x['repeat'] else '否',
          '、'.join(x['hist_ids']) if x['hist_ids'] else '',
          '是' if x['sev'] in ('S1','S2') else '否'] for x in reg]
style_sheet(w, hdr, drows, [10,8,14,14,18,16,10,30,8,10,50,10,12,10,16,10],
    '棉朵BloomBaby · 2025Q4安全检查缺陷登记明细（基准日2025-10-31）',
    notes=['口径：严重度按RI-02矩阵判定；重复缺陷按RI-05判定；优先整改=S1/S2（RI-08）。'])

w = wbk.create_sheet('分组统计')
from collections import Counter
fac_sev = Counter((x['fac'], x['sev']) for x in reg)
cat_c = Counter(x['cat'] for x in reg)
rows1 = [['设施','S1','S2','S3','S4','合计']]
for f in ['HZ','MX','SH','CD']:
    rows1.append([FAC_NAME[f]] + [fac_sev.get((f,s),0) for s in ['S1','S2','S3','S4']] +
                 [sum(fac_sev.get((f,s),0) for s in ['S1','S2','S3','S4'])])
rows1.append(['合计'] + [d['sev_dist'].get(s,0) for s in ['S1','S2','S3','S4']] + [d['n_defects']])
style_sheet(w, rows1[0], rows1[1:], [20,8,8,8,8,8], '按设施×严重度分布', notes=None)

w = wbk.create_sheet('类别统计')
crows = [[c, cat_c[c]] for c in sorted(cat_c, key=lambda x:-cat_c[x])]
crows.append(['合计', d['n_defects']])
style_sheet(w, ['检查类别','缺陷数'], crows, [20,10], '按检查类别统计', notes=None)

w = wbk.create_sheet('重复缺陷清单')
rrows = [[x['no'], x['fac'], FAC_NAME[x['fac']], x['item_name'], x['sit'], x['sev'],
          '、'.join(x['hist_ids']), x['desc'][:40]] for x in reg if x['repeat']]
style_sheet(w, ['缺陷编号','设施','检查项','情形码','严重度','命中历史编号','客观描述摘要'],
    rrows, [10,8,20,10,8,14,50], '重复缺陷清单（共10条）',
    notes=['口径：重复缺陷=同设施+同检查项+同情形码在90天内历史台账存在且历史状态∈（整改中、逾期未整改、已关闭-复发）（RI-05）。'])

w = wbk.create_sheet('口径说明')
for row in [['项目','说明'],
 ['数据源','附件02~05四份设施检查记录（判定=不符合行）+附件06历史缺陷台账+附件07规则'],
 ['缺陷总数','71条（判定=不符合行数）'],
 ['严重度','按附件07情形码→严重度矩阵判定，检查员建议等级仅参考'],
 ['重复缺陷','10条，命中历史编号见重复缺陷清单'],
 ['编号规则','DEF-001~DEF-071，按附件02→05顺序+文件内行序'],
 ['优先整改','S1/S2缺陷42条标注"优先整改"'],
 ['基准日','2025-10-31']]:
    w.append(row)
for row in w.iter_rows(min_row=2):
    for c in row: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
w.column_dimensions['A'].width=14; w.column_dimensions['B'].width=110
wbk.save(OUT)
print('sim deliverable saved')
