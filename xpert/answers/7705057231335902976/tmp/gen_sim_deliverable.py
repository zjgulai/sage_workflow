#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务2 模拟交付物 attempt_deliverable.xlsx —— 按TR-01~08从附件复算生成"""
import json, sys
from pathlib import Path
from collections import Counter
from datetime import date, timedelta
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave36_common import style_sheet
from wave91_common import FAC, REGISTER, CAPA
capa_by_no = {t['defect_no']: t for t in CAPA}
import openpyxl

BASE = Path('/Users/pray/project/xpert/answers/7705057231335902976')
d = json.load(open(BASE/'tmp/derived.json'))
ASOF = d['asof']

def workdays(d0, d1):
    a, b = date.fromisoformat(d0), date.fromisoformat(d1)
    n, dd = 0, a
    while dd < b:
        dd += timedelta(days=1)
        if dd.weekday() < 5: n += 1
    return n

tasks = d['tasks']
reg_by_no = {x['no']: x for x in REGISTER}
OUT = BASE/'simulation/attempt_deliverable.xlsx'

wbk = openpyxl.Workbook()
w = wbk.active; w.title = '进度总览'
status_list = ['已关闭','正常整改中','滞后预警','未启动','待复查','逾期-整改中','逾期-未启动','复查不合格-退回整改']
c = Counter(t['status'] for t in tasks)
rows = [['状态','任务数','占比(%)']]
for st in status_list:
    rows.append([st, c.get(st,0), round(c.get(st,0)/len(tasks)*100,1)])
rows.append(['合计', len(tasks), 100.0])
style_sheet(w, rows[0], rows[1:], [24,10,10], '按状态分布（基准日2025-11-20）',
    notes=['占比=该状态任务数/整改任务总数71；逾期=逾期-整改中+逾期-未启动。'])

w = wbk.create_sheet('逾期清单')
overdue = [t for t in tasks if t['status'].startswith('逾期')]
overdue.sort(key=lambda t: (t['sev'], t['plan']))
rows = [[t['defect_no'], t['fac'], FAC[t['fac']]['name'], t['item'], t['sev'],
         t['plan'], t['progress'], t['status'],
         '提级安全委员会' if t['sev'] in ('S1','S2') else '部门督办'] for t in overdue]
style_sheet(w, ['缺陷编号','设施','检查项','严重度','计划完成日','最新进度(%)','逾期状态','督办层级'],
    rows, [10,8,20,8,12,12,14,16], f'逾期清单（共{len(overdue)}条）',
    notes=['口径：计划完成日<基准日2025-11-20且未关闭即逾期（TR-03④）；督办层级按TR-04。'])

w = wbk.create_sheet('滞后预警清单')
lag = [t for t in tasks if t['status']=='滞后预警']
rows = [[t['defect_no'], t['fac'], t['item'], t['sev'], t['plan'], t['progress'], '—'] for t in lag]
style_sheet(w, ['缺陷编号','设施','检查项','严重度','计划完成日','最新进度(%)','备注'],
    rows, [10,8,20,8,12,12,20], f'滞后预警清单（共{len(lag)}条）',
    notes=['口径：计划完成日≥基准日且最新进度<预期进度×70%（TR-03⑤）。'])

w = wbk.create_sheet('待复查队列')
pend = sorted([t for t in tasks if t['status']=='待复查'], key=lambda t: t['claimed'] or '')
rows = [[t['defect_no'], t['fac'], t['item'], t['sev'], t['claimed'],
         workdays(t['claimed'], ASOF) if t['claimed'] else 0,
         '复查逾期' if (t['claimed'] and workdays(t['claimed'], ASOF) > 5) else '时限内']
        for t in pend]
style_sheet(w, ['缺陷编号','设施','检查项','严重度','报完成日','已过工作日','复查时限判定'],
    rows, [10,8,20,8,12,10,14], f'待复查队列（共{len(pend)}条）',
    notes=['口径：报完成后5个工作日内须复查（TR-05）；已过工作日自报完成日次日起算。'])

w = wbk.create_sheet('复查不合格清单')
fail = [t for t in tasks if t['status']=='复查不合格-退回整改']
rows = [[t['defect_no'], t['fac'], t['item'], t['sev'], t['verify_date'],
         capa_by_no[t['defect_no']]['verify_note']] for t in fail]
style_sheet(w, ['缺陷编号','设施','检查项','严重度','复查日期','复查备注'],
    rows, [10,8,20,8,12,50], f'复查不合格清单（共{len(fail)}条）',
    notes=['口径：复查不合格退回整改，自复查不合格日起7日内重新整改并报复查（TR-06）。'])

w = wbk.create_sheet('口径说明')
for row in [['项目','说明'],
 ['数据源','附件01缺陷登记表71条+附件02整改任务台账+附件03周报明细+附件04复查记录+附件05规则'],
 ['基准日','2025-11-20'],
 ['已关闭','25条（复查合格），关闭率35.2%'],
 ['逾期','30条（逾期-整改中25+逾期-未启动5），占任务42.3%、占未关闭65.2%'],
 ['待复查','5条，其中复查逾期4条（DEF-009/029/049/060）'],
 ['滞后预警','1条（DEF-036）'],
 ['未启动','3条（DEF-054/066/067）'],
 ['复查不合格','1条（DEF-039，退回整改）'],
 ['正常整改中','6条']]:
    w.append(row)
for row in w.iter_rows(min_row=2):
    for c in row: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
w.column_dimensions['A'].width=14; w.column_dimensions['B'].width=110
wbk.save(OUT)
print('sim deliverable saved:', OUT)
