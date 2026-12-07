#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务3 模拟交付物 attempt_deliverable.xlsx —— 按RR-01~06从附件复算生成"""
import json, sys
from pathlib import Path
from collections import Counter
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave36_common import style_sheet
import wave91_common as W
import openpyxl

BASE = Path('/Users/pray/project/xpert/answers/7705057190654168866')
rr = W.RISK_REG
OUT = BASE/'simulation/attempt_deliverable.xlsx'

wbk = openpyxl.Workbook()
w = wbk.active; w.title = '风险清单明细'
srt = sorted(rr, key=lambda x:(-x['score'],-x['incidents'],x['no']))
rows = [[r['no'], r['fac'], W.FAC[r['fac']]['name'], r['activity'], r['hazard'],
         r['L0'], r['S'], r['incidents'], '是' if 1<=r['incidents']<=2 else '',
         r['L'], r['score'], r['level'], r['ctrl'], r['eff']] for r in srt]
style_sheet(w, ['风险编号','设施','作业活动','危险源类型','L0','S','近12月事故数','有事故史','修正L','风险值','等级','现有控制措施','控制有效性'],
    rows, [10,8,22,16,6,6,12,10,8,8,8,28,10],
    '作业安全风险清单明细（42项，按风险值降序）',
    notes=['口径：L=min(5,L0+1)当事故数≥3；1~2标注有事故史；score=L×S；等级按RR-03。'])

w = wbk.create_sheet('重大风险清单')
major = [r for r in rr if r['level']=='重大']
rows = [[r['no'], r['fac'], W.FAC[r['fac']]['name'], r['activity'], r['hazard'],
         r['L'], r['S'], r['score'], r['eff'], '是' if r['incidents']>=3 else ''] for r in major]
style_sheet(w, ['风险编号','设施','作业活动','危险源类型','修正L','S','风险值','控制有效性','事故修正'],
    rows, [10,8,22,16,8,6,8,10,10], f'重大风险清单（{len(major)}项，score≥15）', notes=None)

w = wbk.create_sheet('等级统计')
lc = Counter(r['level'] for r in rr)
rows = [['等级','风险项数','占比(%)']] + [[lv, lc.get(lv,0), round(lc.get(lv,0)/len(rr)*100,1)]
    for lv in ['重大','高','中','低']] + [['合计', len(rr), 100.0]]
style_sheet(w, rows[0], rows[1:], [10,10,10], '按风险等级统计', notes=['占比=该等级项数/风险项总数42。'])

w = wbk.create_sheet('按设施统计')
rows = []
for f in ['HZ','MX','SH','CD']:
    sub=[r for r in rr if r['fac']==f]; cc=Counter(r['level'] for r in sub)
    rows.append([W.FAC[f]['name'], f, len(sub), cc.get('重大',0), cc.get('高',0), cc.get('中',0), cc.get('低',0)])
style_sheet(w, ['设施','编码','风险项数','重大','高','中','低'], rows, [16,8,10,8,8,8,8], '按设施风险等级分布', notes=None)

w = wbk.create_sheet('按危险源类型统计')
hz_rows=[]
for h in sorted(set(r['hazard'] for r in rr)):
    sub=[r for r in rr if r['hazard']==h]; cc=Counter(r['level'] for r in sub)
    hz_rows.append([h,len(sub),cc.get('重大',0),cc.get('高',0),cc.get('中',0),cc.get('低',0)])
hz_rows.sort(key=lambda x:(-x[2],-x[3],-x[1]))
style_sheet(w, ['危险源类型','风险项数','重大','高','中','低'], hz_rows, [20,10,8,8,8,8], '按危险源类型风险等级分布', notes=None)

w = wbk.create_sheet('事故修正说明')
rows = [['风险编号','设施','危险源类型','近12月事故数','L0','修正L','是否修正']] + \
    [[r['no'],r['fac'],r['hazard'],r['incidents'],r['L0'],r['L'],'是' if r['L']!=r['L0'] else '否']
     for r in rr if r['incidents']>0]
style_sheet(w, rows[0], rows[1:], [10,8,16,12,6,8,10], '事故修正明细', notes=['口径：n≥3→L=min(5,L0+1)；n=1~2→L=L0标注有事故史（RR-02）。'])

w = wbk.create_sheet('口径说明')
for row in [['项目','说明'],
 ['数据源','附件01识别清单42项+附件02事故台账22条+附件03缺陷汇总+附件04规则'],
 ['基准日','2025-11-20；事故窗口2024-11-20~2025-10-31'],
 ['风险项数','42项=附件01序号1~42'],
 ['等级分布','重大11/高22/中3/低6（score=L×S，RR-03）'],
 ['事故修正','7项事故数≥3修正L+1（RSK-01/04/05/14/20/22/23）'],
 ['重大风险','杭州仓5项+墨西哥仓6项，人工搬运/叉车碰撞/锂电热失控为主'],
 ['缺陷佐证','71条检查缺陷（S1:6/S2:36/S3:21/S4:8）与重复缺陷10条为佐证']]:
    w.append(row)
for row in w.iter_rows(min_row=2):
    for c in row: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
w.column_dimensions['A'].width=14; w.column_dimensions['B'].width=110
wbk.save(OUT)
print('sim deliverable saved')
