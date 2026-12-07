#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务4 模拟交付物 attempt_deliverable.xlsx —— 按PC-01~08从附件复算生成"""
import json, sys
from pathlib import Path
from collections import Counter
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave36_common import style_sheet
import openpyxl

BASE = Path('/Users/pray/project/xpert/answers/7705057476848226111')
d = json.load(open(BASE/'tmp/derived.json'))
items = d['items']
OUT = BASE/'simulation/attempt_deliverable.xlsx'
CLS_NAME = {'M1':'重大风险控制提升','M2':'高风险失控专项','M3':'逾期整改恢复','M4':'重复缺陷系统整改',
            'M5a':'待复查逾期复查','M5b':'未启动督办','M5c':'滞后预警恢复','M5d':'复查不合格重改'}
DL = {'P0':'2025-11-27','P1':'2025-12-20','P2':'2026-01-19'}
pc = Counter(i['prio'] for i in items)

wbk = openpyxl.Workbook()
w = wbk.active; w.title = '计划总览'
rows = [['来源类别','措施数','P0','P1','P2']]
for c in ['M1','M2','M3','M4','M5a','M5b','M5c','M5d']:
    sub=[i for i in items if i['cls']==c]
    rows.append([CLS_NAME[c], len(sub),
                 sum(1 for i in sub if i['prio']=='P0'),
                 sum(1 for i in sub if i['prio']=='P1'),
                 sum(1 for i in sub if i['prio']=='P2')])
rows.append(['合计', len(items), pc.get('P0',0), pc.get('P1',0), pc.get('P2',0)])
style_sheet(w, rows[0], rows[1:], [22,10,8,8,8], '整改计划总览（优先级×来源）',
    notes=['口径：P0=立即启动（11-27前）、P1=30日内（12-20前）、P2=60日内（01-19前）。'])

w = wbk.create_sheet('整改措施明细')
order={'P0':0,'P1':1,'P2':2}
srt=sorted(items,key=lambda i:(order[i['prio']],i['cls'],i['ref']))
rows=[[f'GP-{k+1:03d}',CLS_NAME[i['cls']],i['cls'],i['ref'],i['fac'],i['title'],
       i['measure'],i['prio'],i['dept'],i['deadline'],i['acc'],i['appr'],i['link']]
      for k,i in enumerate(srt)]
style_sheet(w,['计划编号','来源类别','类别码','关联编号','设施','措施名称','整改措施','优先级','责任部门','计划完成日','验收标准','审批层级','关联任务'],
    rows,[10,18,8,10,8,34,34,8,14,12,44,12,10],
    f'安全整改计划措施明细（{len(items)}项，按优先级排序）',
    notes=['口径：编号GP-001~062按P0→P1→P2+类别+关联编号排序。'])

w = wbk.create_sheet('分周排期')
weeks=[('W1','2025-11-20','2025-11-26','P0启动周：全部P0措施签批启动+每日巡查'),
       ('W2','2025-11-27','2025-12-05','P0节点周：P0计划完成日11-27，保障期巡查+日报'),
       ('W3','2025-12-06','2025-12-12','P1启动周：P1措施启动+M3逾期S3恢复'),
       ('W4','2025-12-13','2025-12-20','P1节点周：P1计划完成日12-20清零'),
       ('W5','2025-12-21','2026-01-19','P2节点周：P2计划完成日01-19清零+复发监控')]
rows=[list(x) for x in weeks]
for p in ['P0','P1','P2']:
    rows.append([p,DL[p],DL[p],f'{p}措施{pc.get(p,0)}项计划完成日={DL[p]}'])
style_sheet(w,['周期','开始','结束','安排'],rows,[8,12,12,80],'整改计划分周排期',notes=None)

w = wbk.create_sheet('审批与验收规则')
for row in [['项目','内容'],
 ['审批层级','P0→安全委员会；P1→安全总监审批+安全管理部备案；P2→安全管理部备案（PC-06）'],
 ['验收标准','按PC-05分措施类别：M1复评降级+4周无事故；M2控制替换复评；M3复查合格+90天监控；M4根因+90天无复发；M5a~d各有对应标准'],
 ['里程碑','①11-20~12-05大促保障期P0每日巡查+日报；②12-20 P1清零；③01-19 P2清零；④每周五17:00进度周报'],
 ['复发监控','M3/M4措施关闭后纳入90天复发监控，复发即重启P0流程']]:
    w.append(row)
for row in w.iter_rows(min_row=2):
    for c in row: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
w.column_dimensions['A'].width=14; w.column_dimensions['B'].width=110

w = wbk.create_sheet('口径说明')
for row in [['项目','说明'],
 ['数据源','附件01风险清单42项+附件02整改台账71项+附件03缺陷登记71条+附件04规则PC-01~08'],
 ['基准日','2025-11-20；双11大促11-08启动处于保障期'],
 ['计划规模','62项措施：P0=41/P1=18/P2=3'],
 ['分类构成','M1重大风险11+M2高风险失控2+M3逾期恢复30+M4重复缺陷10+M5闭环堵点9'],
 ['期限规则','P0→11-27；P1→12-20；P2→01-19；待复查逾期→11-25（3个工作日）'],
 ['审批规则','P0安全委员会/P1安全总监/P2安全管理部备案'],
 ['验收规则','按PC-05分措施类别，关闭后90天复发监控']]:
    w.append(row)
for row in w.iter_rows(min_row=2):
    for c in row: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
w.column_dimensions['A'].width=14; w.column_dimensions['B'].width=110
wbk.save(OUT)
print('sim deliverable saved')
