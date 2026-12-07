#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057231335902976 · 设施与作业安全治理工作流/跟踪安全整改进度
场景：承接2025Q4安全检查缺陷登记（71条），安全管理部跟踪整改进度。
基准日 2025-11-20。

判定规则（附件05 TR-01~08）：
- 计划完成日=缺陷发现日期+SLA(S1:7/S2:15/S3:30/S4:60)，以台账为准
- 状态优先级：复查合格→已关闭；复查不合格→退回整改；报完成待复查→待复查；
  计划完成日<基准日且未关闭→逾期(整改中/未启动)；计划完成日≥基准日按预期进度判滞后；
  其余→正常整改中/未启动
- 滞后预警：实际进度<预期进度×70%（预期=已过天数/整改总天数，周期=发现日→计划完成日）
- 待复查时限：报完成后5个工作日内须复查，超时列复查逾期
- 逾期分级：S1/S2逾期→提级安全委员会；S3/S4逾期→部门督办

生成 attachments(5份xlsx) + deliverables + tmp/derived.json
"""
import json, os, sys
from collections import Counter
from datetime import date, timedelta
from pathlib import Path
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave91_common as W
from wave36_common import style_sheet
import openpyxl

BASE = Path('/Users/pray/project/xpert/answers/7705057231335902976')
ATT, DEL, TMP = BASE/'attachments', BASE/'deliverables', BASE/'tmp'
for d in (ATT, DEL, TMP): d.mkdir(parents=True, exist_ok=True)

ASOF = W.ASOF_T2

def workdays(d0, d1):
    """d0(不含)→d1(含)之间工作日数(Mon-Fri)"""
    a, b = date.fromisoformat(d0), date.fromisoformat(d1)
    n, d = 0, a
    while d < b:
        d += timedelta(days=1)
        if d.weekday() < 5: n += 1
    return n

# ============ derived ============
reg = W.REGISTER
capa = W.CAPA
status_c = Counter(t['status'] for t in capa)
sev_status = {(s, st): sum(1 for t in capa if t['sev']==s and t['status']==st)
              for s in ['S1','S2','S3','S4'] for st in status_c}
fac_status = Counter((t['fac'], t['status']) for t in capa)
open_tasks = [t for t in capa if t['status'] != '已关闭']
overdue = [t for t in capa if t['status'].startswith('逾期')]
overdue_s12 = [t for t in overdue if t['sev'] in ('S1','S2')]
pending = [t for t in capa if t['status'] == '待复查']
pending_overdue = [t for t in pending if t['claimed'] and workdays(t['claimed'], ASOF) > 5]
closed = [t for t in capa if t['status'] == '已关闭']
fail = [t for t in capa if t['status'] == '复查不合格-退回整改']
lag = [t for t in capa if t['status'] == '滞后预警']
idle = [t for t in capa if t['status'] == '未启动']
ontrack = [t for t in capa if t['status'] == '正常整改中']

derived = {
 'asof': ASOF, 'n_tasks': len(capa),
 'status_dist': dict(status_c),
 'closed': len(closed), 'open': len(open_tasks),
 'overdue': len(overdue), 'overdue_s12': len(overdue_s12),
 'pending': len(pending), 'pending_overdue': [t['defect_no'] for t in pending_overdue],
 'fail': [t['defect_no'] for t in fail],
 'lag': [t['defect_no'] for t in lag], 'idle': [t['defect_no'] for t in idle],
 'ontrack': len(ontrack),
 'sev_status': {f'{s}|{st}': c for (s, st), c in sev_status.items()},
 'fac_status': {f'{f}|{st}': c for (f, st), c in fac_status.items()},
 'close_rate': round(len(closed)/len(capa)*100, 1),
 'overdue_rate': round(len(overdue)/len(capa)*100, 1),
 'overdue_open_rate': round(len(overdue)/len(open_tasks)*100, 1),
 'tasks': [{k: t[k] for k in ('defect_no','fac','sev','cat','item','dept','measure','plan','start','progress','week_status','claimed','verify','verify_date','status')} for t in capa],
 'weekly_n': len(W.WEEKLY), 'verify_n': len(W.VERIFY),
}
json.dump(derived, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1)
print('status', dict(status_c))
print('overdue', len(overdue), 's12', len(overdue_s12), 'pending', len(pending),
      'pending_overdue', derived['pending_overdue'], 'fail', derived['fail'])
print('close_rate', derived['close_rate'], 'overdue_rate', derived['overdue_rate'])

# ============ 附件01 缺陷登记表 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '缺陷登记'
hdr = ['缺陷编号','设施','设施名称','检查类别','检查项','检查区域','情形码','严重度','严重度名称','客观描述','检查日期','重复缺陷']
rows = [[d0['no'], d0['fac'], W.FAC[d0['fac']]['name'], d0['cat'], d0['item_name'], d0['zone'],
         d0['sit'], d0['sev'], d0['sev_name'], d0['desc'], d0['date'],
         '是' if d0['repeat'] else '否'] for d0 in reg]
style_sheet(ws, hdr, rows, [10,8,14,14,18,16,10,8,10,50,12,10],
    '棉朵BloomBaby · 2025Q4安全检查缺陷登记表（基准日2025-10-31，共71条）',
    notes=['口径：本表为已确认的缺陷登记结果，严重度按安全检查缺陷判定矩阵；重复缺陷标记按历史台账90天规则判定。整改任务与本表一一对应。'])
wb.save(ATT/'附件01_安全检查缺陷登记表.xlsx')

# ============ 附件02 整改任务台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '整改任务台账'
hdr = ['任务编号','缺陷编号','设施','检查项','严重度','责任部门','整改措施','缺陷发现日期','计划完成日','整改启动日','最新进度(%)','周报状态','整改方报完成日','复查结果','复查日期','复查备注']
rows = []
for i, t in enumerate(capa, 1):
    d0 = next(x for x in reg if x['no'] == t['defect_no'])
    rows.append([f'CAPA-{i:03d}', t['defect_no'], t['fac'], t['item'], t['sev'],
                 t['dept'], t['measure'], d0['date'], t['plan'], t['start'],
                 t['progress'], t['week_status'], t['claimed'] or '',
                 t['verify'] or '', t['verify_date'] or '', t['verify_note'] or ''])
style_sheet(ws, hdr, rows, [10,10,8,20,8,14,40,12,12,12,12,14,12,12,12,30],
    '棉朵BloomBaby · 安全整改任务台账（71项，基准日2025-11-20）',
    notes=['口径：计划完成日=缺陷发现日期+SLA（S1:7天/S2:15天/S3:30天/S4:60天）；最新进度=最近一期周报（2025-11-19）进度值；周报状态∈（未启动、进行中、已完成-待复查、已完成-已复查、已完成-复查不合格）；复查结果∈（合格、不合格、待复查）。'])
wb.save(ATT/'附件02_安全整改任务台账.xlsx')

# ============ 附件03 整改进度周报 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '周报明细'
rows = [[r['defect_no'], r['week'], r['progress'], r['fac'], r['sev']] for r in W.WEEKLY]
style_sheet(ws, ['缺陷编号','周报期','进度(%)','设施','严重度'],
    rows, [10,12,10,8,8],
    '棉朵BloomBaby · 安全整改进度周报明细（2025-10-31/11-07/11-14/11-19四期）',
    notes=['口径：每周五17:00各责任部门提交进度；进度为该缺陷整改任务整体完成百分比；未启动任务首次出现于启动后首个周报期；11-19为最新一期。'])
wb.save(ATT/'附件03_整改进度周报.xlsx')

# ============ 附件04 复查验证记录 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '复查验证'
rows = [[v['task_defect'], v['fac'], v['date'], v['result'], v['note']] for v in W.VERIFY]
style_sheet(ws, ['缺陷编号','设施','复查日期','复查结果','复查备注'],
    rows, [10,8,12,10,50],
    '棉朵BloomBaby · 整改复查验证记录（截至2025-11-20）',
    notes=['口径：复查由安全管理部执行；合格=整改到位予以关闭；不合格=退回整改；待复查=整改方已报完成等待复查。复查结果为关闭判定的唯一依据。'])
wb.save(ATT/'附件04_复查验证记录.xlsx')

# ============ 附件05 跟踪判定规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '跟踪判定规则'
RULES = [
 ('TR-01','跟踪范围','附件01缺陷登记表全部71条缺陷对应的整改任务纳入跟踪；每条缺陷对应唯一整改任务（任务编号CAPA-001~071）。','附件01/02'),
 ('TR-02','计划完成日','计划完成日=缺陷发现日期+SLA天数：S1致命=7天、S2严重=15天、S3一般=30天、S4轻微=60天；以附件02台账"计划完成日"列为准。','附件02'),
 ('TR-03','状态判定优先级','按以下优先级判定基准日状态：①复查结果=合格→已关闭；②复查结果=不合格→复查不合格-退回整改；③周报状态=已完成-待复查→待复查；④计划完成日<基准日(2025-11-20)且未关闭→逾期（最新进度>0为逾期-整改中，=0为逾期-未启动）；⑤计划完成日≥基准日：预期进度=min(100,已过天数/整改总天数×100)（整改周期=缺陷发现日期→计划完成日），最新进度<预期进度×70%→滞后预警，否则正常整改中；⑥周报状态=未启动→未启动。','附件02/03/04'),
 ('TR-04','逾期分级','逾期任务按严重度分级督办：S1/S2逾期→提级至安全委员会并抄送分管副总；S3/S4逾期→责任部门负责人督办。','本规则'),
 ('TR-05','待复查时限','整改方报完成后5个工作日（周一至周五，不含节假日）内须完成复查；超过5个工作日仍未复查的列入"复查逾期"清单，复查责任人为安全管理部。','附件02/04'),
 ('TR-06','复查不合格处理','复查不合格的任务退回整改，自复查不合格日起7日内重新整改并报复查；退回期间仍按逾期口径跟踪。','附件04'),
 ('TR-07','进度口径','最新进度=附件03最近一期周报（2025-11-19）对应进度值；周报明细用于核对进度趋势，台账"最新进度"列为判定依据。','附件02/03'),
 ('TR-08','输出口径','跟踪报告须含：进度总览（按状态/按设施/按严重度）、逾期清单（含分级）、滞后预警清单、待复查队列（含复查逾期标记）、复查不合格清单；各清单计数与总览一致。','本规则'),
]
style_sheet(ws, ['规则编号','规则名称','规则内容','判定依据'],
    [list(r) for r in RULES], [10,16,95,20],
    '棉朵BloomBaby · 安全整改进度跟踪判定规则（TR-01~TR-08，安全管理部2025-11-20版）',
    notes=['基准日：2025-11-20；判定顺序：TR-02确定截止→TR-03判定状态→TR-04/05/06分级与时限→TR-07进度口径→TR-08输出。'])
wb.save(ATT/'附件05_整改跟踪判定规则.xlsx')

# ============ 交付物 ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '进度总览'
status_list = ['已关闭','正常整改中','滞后预警','未启动','待复查','逾期-整改中','逾期-未启动','复查不合格-退回整改']
rows = [['状态', '任务数', '占比(%)']]
for st in status_list:
    c = status_c.get(st, 0)
    rows.append([st, c, round(c/len(capa)*100,1)])
rows.append(['合计', len(capa), 100.0])
style_sheet(w, rows[0], rows[1:], [24,10,10], '按状态分布（基准日2025-11-20）',
    notes=['占比=该状态任务数/整改任务总数71；逾期=逾期-整改中+逾期-未启动。'])

w = wbk.create_sheet('逾期清单')
overdue.sort(key=lambda t: (t['sev'], t['plan']))
rows = [[t['defect_no'], t['fac'], W.FAC[t['fac']]['name'], t['item'], t['sev'],
         t['plan'], t['progress'], '逾期-整改中' if t['progress']>0 else '逾期-未启动',
         '提级安全委员会' if t['sev'] in ('S1','S2') else '部门督办'] for t in overdue]
style_sheet(w, ['缺陷编号','设施','检查项','严重度','计划完成日','最新进度(%)','逾期状态','督办层级'],
    rows, [10,8,20,8,12,12,14,16], f'逾期清单（共{len(overdue)}条，S1/S2提级{len(overdue_s12)}条）',
    notes=['口径：计划完成日<基准日2025-11-20且未关闭即逾期（TR-03④）；督办层级按TR-04。'])

w = wbk.create_sheet('滞后预警清单')
rows = [[t['defect_no'], t['fac'], t['item'], t['sev'], t['plan'], t['progress'],
         '—'] for t in lag]
style_sheet(w, ['缺陷编号','设施','检查项','严重度','计划完成日','最新进度(%)','备注'],
    rows, [10,8,20,8,12,12,20], f'滞后预警清单（共{len(lag)}条）',
    notes=['口径：计划完成日≥基准日且最新进度<预期进度×70%（TR-03⑤）。'])

w = wbk.create_sheet('待复查队列')
pend_sorted = sorted(pending, key=lambda t: t['claimed'] or '')
rows = [[t['defect_no'], t['fac'], t['item'], t['sev'], t['claimed'],
         workdays(t['claimed'], ASOF) if t['claimed'] else 0,
         '复查逾期' if (t['claimed'] and workdays(t['claimed'], ASOF) > 5) else '时限内'] for t in pend_sorted]
style_sheet(w, ['缺陷编号','设施','检查项','严重度','报完成日','已过工作日','复查时限判定'],
    rows, [10,8,20,8,12,10,14], f'待复查队列（共{len(pending)}条，复查逾期{len(pending_overdue)}条）',
    notes=['口径：报完成后5个工作日内须复查（TR-05）；已过工作日自报完成日次日起算（周一至周五）。'])

w = wbk.create_sheet('复查不合格清单')
rows = [[t['defect_no'], t['fac'], t['item'], t['sev'], t['verify_date'],
         t['verify_note']] for t in fail]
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
wbk.save(DEL/'安全整改进度跟踪报告.xlsx')
print('deliverable saved')
