#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057476848226111 · 设施与作业安全治理工作流/制定安全整改计划
基准日 2025-11-20。输入=风险评估清单(含等级)+整改台账(含状态)+缺陷登记+计划规则PC-01~08。
计划范围5类62项；优先级P0/P1/P2；期限P0→11-27/P1→12-20/P2→01-19；待复查逾期→3工作日(11-25)。
生成 attachments(4份xlsx)+deliverables+tmp/derived.json
"""
import json, sys
from collections import Counter
from datetime import date, timedelta
from pathlib import Path
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave91_common as W
from wave36_common import style_sheet
import openpyxl

BASE = Path('/Users/pray/project/xpert/answers/7705057476848226111')
ATT, DEL, TMP = BASE/'attachments', BASE/'deliverables', BASE/'tmp'
for d in (ATT, DEL, TMP): d.mkdir(parents=True, exist_ok=True)
ASOF = '2025-11-20'

def workdays(d0, d1):
    a, b = date.fromisoformat(d0), date.fromisoformat(d1); n, dd = 0, a
    while dd < b:
        dd += timedelta(days=1)
        if dd.weekday() < 5: n += 1
    return n

reg = W.REGISTER; capa = W.CAPA; rr = W.RISK_REG
reg_by_no = {r['no']: r for r in reg}
capa_by_no = {t['defect_no']: t for t in capa}

RISK_DEPT = lambda r: ('供应链中心' if r['hazard'].startswith(('HZ-06','HZ-07'))
                       else ('仓储运营部' if r['fac'] in W.WH else '门店运营部'))
DL = {'P0': '2025-11-27', 'P1': '2025-12-20', 'P2': '2026-01-19'}
APPR = {'P0': '安全委员会', 'P1': '安全总监', 'P2': '安全管理部备案'}

def prio_of(sev_or_lvl):
    return 'P0' if sev_or_lvl in ('S1','S2','重大') else ('P1' if sev_or_lvl in ('S3','高') else 'P2')

ACC = {
 'M1': '控制措施落地并经安全管理部复评确认风险等级下降；连续4周无同类事故/未遂',
 'M2': '失效控制措施更换/补强并复评为有效或部分有效；纳入月度复查',
 'M3': '整改到位并经安全管理部复查合格予以关闭；关闭后纳入90天复发监控',
 'M4': '系统性根因措施落地+对应检查项复查合格+90天内无同类缺陷复发',
 'M5a': '复查完成并出具合格/不合格结论；不合格转M3口径继续跟踪',
 'M5b': '整改启动并于启动后首个周报期报送进度；按计划完成日节点管控',
 'M5c': '进度恢复至预期进度80%以上或完成整改',
 'M5d': '重新整改完成并报复查，复查合格关闭',
}
MEASURE_T = {
 'M1': '风险控制提升专项：落实{ctrl_new}，复评降级',
 'M2': '失效控制替换专项：{ctrl_new}并复评',
 'M3': '逾期整改恢复：{measure}，限期完成并报复查',
 'M4': '重复缺陷系统整改：根因分析+{measure}+90天复发监控',
 'M5a': '完成待复查项复查并出具结论',
 'M5b': '启动整改并提交启动计划与首周进度',
 'M5c': '恢复进度至预期80%以上并完成节点验收',
 'M5d': '退回整改重新实施并报复查',
}
CTRL_NEW = {'人工搬运':'叉车+双人作业刚性标识+防割手套配发+搬运辅具',
 '叉车碰撞':'行人物理隔离+限速+盲区镜/报警',
 '锂电热失控':'分区存放+温控+通风+氢气报警+应急处置预案',
 '滑倒绊倒':'地面防滑+照明改造+通道清障+反光背心',
 '化学品':'SDS分区+GHS标签+温控+通风+应急物资',
 '高处坠落':'防坠网/安全带+护栏补齐+登高审批',
 '物体打击':'护栏加固+定期检查+警戒区',
 '触电':'线路巡检+漏电保护+插座整改',
 '噪音':'耳塞强制配发+隔声+轮岗',
 '机械伤害':'停机上锁+维保规程+防护罩'}
def ctrl_new(hz):
    for k, v in CTRL_NEW.items():
        if k in hz: return v
    return '控制措施补强'

items = []
def add(cls, ref, fac, title, sev_key, dept, deadline=None, acc=None, link=''):
    p = 'P0' if cls in ('M1',) else prio_of(sev_key)
    if cls == 'M3': p = prio_of(sev_key)
    if cls == 'M4': p = prio_of(sev_key)
    if cls == 'M5a': p = 'P0'
    if cls == 'M5b' or cls == 'M5c' or cls == 'M5d': p = prio_of(sev_key)
    dl = deadline or DL[p]
    items.append(dict(cls=cls, ref=ref, fac=fac, title=title, prio=p, dept=dept,
                      deadline=dl, acc=acc, appr=APPR[p], link=link))

# M1 重大风险
for r in rr:
    if r['level'] == '重大':
        hzname = r['hazard'][5:]
        add('M1', r['no'], r['fac'],
            f"{r['activity']}·{hzname} 重大风险控制提升", '重大', RISK_DEPT(r),
            acc=ACC['M1'])
        items[-1]['measure'] = MEASURE_T['M1'].format(ctrl_new=ctrl_new(r['hazard']))
# M2 高风险无效控制
for r in rr:
    if r['level'] == '高' and r['eff'] == '无效':
        add('M2', r['no'], r['fac'],
            f"{r['activity']}·{r['hazard'][5:]} 失效控制替换", '高', RISK_DEPT(r),
            acc=ACC['M2'])
        items[-1]['measure'] = MEASURE_T['M2'].format(ctrl_new=ctrl_new(r['hazard']))
# M3 逾期整改恢复
for t in capa:
    if t['status'].startswith('逾期'):
        d0 = reg_by_no[t['defect_no']]
        add('M3', t['defect_no'], t['fac'],
            f"{d0['item_name']}·{d0['sit_desc'][:18]} 逾期整改恢复", t['sev'], t['dept'],
            acc=ACC['M3'], link=f"CAPA-{capa.index(t)+1:03d}")
        items[-1]['measure'] = MEASURE_T['M3'].format(measure=t['measure'])
# M4 重复缺陷系统整改
for d0 in reg:
    if d0['repeat']:
        t = capa_by_no[d0['no']]
        add('M4', d0['no'], d0['fac'],
            f"{d0['item_name']}·{d0['sit_desc'][:18]} 重复缺陷系统整改", d0['sev'], t['dept'],
            acc=ACC['M4'], link=f"CAPA-{capa.index(t)+1:03d}")
        items[-1]['measure'] = MEASURE_T['M4'].format(measure=t['measure'])
# M5 闭环堵点
pend_over = [t for t in capa if t['status']=='待复查' and t['claimed'] and workdays(t['claimed'], ASOF) > 5]
for t in pend_over:
    d0 = reg_by_no[t['defect_no']]
    add('M5a', t['defect_no'], t['fac'],
        f"{d0['item_name']}·待复查逾期完成复查", 'S2', '安全管理部',
        deadline='2025-11-25', acc=ACC['M5a'], link=f"CAPA-{capa.index(t)+1:03d}")
    items[-1]['measure'] = MEASURE_T['M5a']
for t in capa:
    if t['status'] == '未启动':
        d0 = reg_by_no[t['defect_no']]
        add('M5b', t['defect_no'], t['fac'],
            f"{d0['item_name']}·未启动督办启动", t['sev'], t['dept'],
            acc=ACC['M5b'], link=f"CAPA-{capa.index(t)+1:03d}")
        items[-1]['measure'] = MEASURE_T['M5b']
for t in capa:
    if t['status'] == '滞后预警':
        d0 = reg_by_no[t['defect_no']]
        add('M5c', t['defect_no'], t['fac'],
            f"{d0['item_name']}·滞后预警恢复进度", t['sev'], t['dept'],
            acc=ACC['M5c'], link=f"CAPA-{capa.index(t)+1:03d}")
        items[-1]['measure'] = MEASURE_T['M5c']
for t in capa:
    if t['status'] == '复查不合格-退回整改':
        d0 = reg_by_no[t['defect_no']]
        add('M5d', t['defect_no'], t['fac'],
            f"{d0['item_name']}·复查不合格退回重改", t['sev'], t['dept'],
            acc=ACC['M5d'], link=f"CAPA-{capa.index(t)+1:03d}")
        items[-1]['measure'] = MEASURE_T['M5d']

pc = Counter(i['prio'] for i in items); mc = Counter(i['cls'] for i in items)
print('items', len(items), 'prio', dict(pc), 'cls', dict(mc))

derived = {
 'asof': ASOF, 'n_items': len(items),
 'prio_dist': dict(pc), 'cls_dist': dict(mc),
 'by_cls_prio': {f'{c}|{p}': sum(1 for i in items if i['cls']==c and i['prio']==p)
                 for c in ['M1','M2','M3','M4','M5a','M5b','M5c','M5d'] for p in ['P0','P1','P2']},
 'items': items,
 'milestones': ['2025-11-20~12-05 双11大促保障期：P0措施每日巡查+进度日报',
                '2025-12-20 P1措施清零', '2026-01-19 P2措施清零',
                '每周五17:00进度周报（沿用TR-07口径）'],
}
json.dump(derived, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1)

# ============ 附件01 风险评估清单（含结论，作为计划输入） ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '风险评估清单'
rows = [[r['no'], r['fac'], W.FAC[r['fac']]['name'], r['activity'], r['hazard'],
         r['L'], r['S'], r['incidents'], r['score'], r['level'], r['ctrl'], r['eff']]
        for r in rr]
style_sheet(ws, ['风险编号','设施','设施名称','作业活动','危险源类型','修正L','S','近12月事故数','风险值','等级','现有控制措施','控制有效性'],
    rows, [10,8,14,22,16,8,6,12,8,8,28,10],
    '棉朵BloomBaby · 作业安全风险评估清单（42项，基准日2025-11-20，承接风险评估结论）',
    notes=['口径：score=L×S；等级阈值≥15重大/8~14高/4~7中/≤3低；本表为已确认的评估结论，作为整改计划输入。'])
wb.save(ATT/'附件01_作业安全风险评估清单.xlsx')

# ============ 附件02 整改任务台账与状态 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '整改台账'
rows = [[f'CAPA-{i+1:03d}', t['defect_no'], t['fac'], t['item'], t['sev'], t['dept'],
         t['measure'], t['plan'], t['start'], t['progress'], t['week_status'],
         t['status'], t['claimed'] or '', t['verify'] or '']
        for i, t in enumerate(capa)]
style_sheet(ws, ['任务编号','缺陷编号','设施','检查项','严重度','责任部门','整改措施','计划完成日','整改启动日','最新进度(%)','周报状态','跟踪状态','报完成日','复查结果'],
    rows, [10,10,8,20,8,14,36,12,12,12,16,16,12,10],
    '棉朵BloomBaby · 安全整改任务台账与跟踪状态（71项，基准日2025-11-20）',
    notes=['口径：跟踪状态承接整改进度跟踪结论（TR-01~08）；逾期=计划完成日<基准日且未关闭。'])
wb.save(ATT/'附件02_安全整改任务台账与状态.xlsx')

# ============ 附件03 缺陷登记表 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '缺陷登记'
rows = [[d0['no'], d0['fac'], W.FAC[d0['fac']]['name'], d0['cat'], d0['item_name'],
         d0['zone'], d0['sit'], d0['sev'], d0['sev_name'], d0['desc'][:40],
         d0['date'], '是' if d0['repeat'] else '否'] for d0 in reg]
style_sheet(ws, ['缺陷编号','设施','设施名称','检查类别','检查项','检查区域','情形码','严重度','严重度名称','客观描述摘要','检查日期','重复缺陷'],
    rows, [10,8,14,14,18,14,10,8,10,44,12,10],
    '棉朵BloomBaby · 2025Q4安全检查缺陷登记表（71条，基准日2025-10-31）',
    notes=['口径：缺陷=检查判定"不符合"；重复缺陷=90天内同设施同检查项同情形码历史未闭环。'])
wb.save(ATT/'附件03_安全检查缺陷登记表.xlsx')

# ============ 附件04 整改计划制定规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '计划制定规则'
RULES = [
 ('PC-01','计划范围','整改计划覆盖五类措施共62项：M1重大风险控制提升11项（附件01等级=重大）；M2高风险失控专项2项（等级=高且控制有效性=无效）；M3逾期整改恢复30项（附件02跟踪状态=逾期-*）；M4重复缺陷系统整改10项（附件03重复缺陷=是）；M5闭环堵点清理9项（待复查逾期4+未启动3+滞后预警1+复查不合格1）。同一对象可因措施不同分属多类，须在关联编号列互引。','附件01/02/03'),
 ('PC-02','优先级判定','P0=立即启动：M1全部+M3中S1/S2逾期+M4中S1/S2重复缺陷+M5a待复查逾期；P1=30日内：M2全部+M3中S3逾期+M4中S3重复缺陷+M5b/c/d中S3项；P2=60日内：M3/M4/M5中S4项。优先级由关联对象严重度/风险等级机械判定，不得主观上调。','本规则'),
 ('PC-03','完成期限','P0措施计划完成日=2025-11-27（基准日+7天，双11保障期内）；P1=2025-12-20（+30天）；P2=2026-01-19（+60天）；例外：M5a待复查逾期须在报完成后3个工作日内完成复查，计划完成日=2025-11-25。','本规则'),
 ('PC-04','责任部门','M1/M2风险类：危险源为化学品/锂电热失控→供应链中心；设施为仓库(HZ/MX)→仓储运营部；设施为体验店(SH/CD)→门店运营部。M3/M4/M5缺陷类：沿用附件02责任部门。M5a复查责任=安全管理部。','附件01/02'),
 ('PC-05','验收标准','每项措施须写可验证验收标准：M1=控制落地+复评降级+4周无同类事故；M2=失效控制替换+复评有效/部分有效；M3=复查合格关闭+90天复发监控；M4=根因措施+90天无复发；M5a=复查出结论；M5b=启动并报首周进度；M5c=进度恢复≥预期80%；M5d=重改完成报复查。','本规则'),
 ('PC-06','审批层级','P0→安全委员会审批；P1→安全总监审批并报安全管理部备案；P2→安全管理部备案。计划须经对应层级签批后生效。','本规则'),
 ('PC-07','里程碑','①2025-11-20~12-05双11大促保障期：P0措施每日巡查+每日进度简报；②2025-12-20：P1措施全部清零；③2026-01-19：P2措施全部清零；④每周五17:00提交进度周报（沿用TR-07口径）。','本规则'),
 ('PC-08','输出口径','交付《安全整改计划》xlsx须含：计划总览（优先级×来源交叉计数）、整改措施明细（62项全量：编号/类别/关联编号/设施/措施/优先级/责任部门/计划完成日/验收标准/审批层级）、分周排期、审批与验收规则、里程碑、口径说明；各表计数勾稽一致。','本规则'),
]
style_sheet(ws, ['规则编号','规则名称','规则内容','判定依据'],
    [list(r) for r in RULES], [10,18,100,16],
    '棉朵BloomBaby · 安全整改计划制定规则（PC-01~PC-08，安全管理部2025-11-20版）',
    notes=['基准日：2025-11-20；双11大促11-08启动，处于保障期。'])
wb.save(ATT/'附件04_整改计划制定规则.xlsx')

# ============ 交付物 ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '计划总览'
CLS_NAME = {'M1':'重大风险控制提升','M2':'高风险失控专项','M3':'逾期整改恢复','M4':'重复缺陷系统整改',
            'M5a':'待复查逾期复查','M5b':'未启动督办','M5c':'滞后预警恢复','M5d':'复查不合格重改'}
rows = [['来源类别','措施数','P0','P1','P2']]
for c in ['M1','M2','M3','M4','M5a','M5b','M5c','M5d']:
    sub = [i for i in items if i['cls']==c]
    rows.append([CLS_NAME[c], len(sub),
                 sum(1 for i in sub if i['prio']=='P0'),
                 sum(1 for i in sub if i['prio']=='P1'),
                 sum(1 for i in sub if i['prio']=='P2')])
rows.append(['合计', len(items), pc.get('P0',0), pc.get('P1',0), pc.get('P2',0)])
style_sheet(w, rows[0], rows[1:], [22,10,8,8,8], '整改计划总览（优先级×来源）',
    notes=['口径：P0=立即启动（11-27前）、P1=30日内（12-20前）、P2=60日内（01-19前）；PC-02判定。'])

w = wbk.create_sheet('整改措施明细')
order = {'P0':0,'P1':1,'P2':2}
srt = sorted(items, key=lambda i:(order[i['prio']], i['cls'], i['ref']))
rows = [[f'GP-{k+1:03d}', CLS_NAME[i['cls']], i['cls'], i['ref'], i['fac'],
         W.FAC[i['fac']]['name'], i['title'], i['measure'], i['prio'], i['dept'],
         i['deadline'], i['acc'], i['appr'], i['link']] for k, i in enumerate(srt)]
style_sheet(w, ['计划编号','来源类别','类别码','关联编号','设施','设施名称','措施名称','整改措施','优先级','责任部门','计划完成日','验收标准','审批层级','关联任务'],
    rows, [10,18,8,10,8,14,34,34,8,14,12,44,12,10],
    f'安全整改计划措施明细（{len(items)}项，按优先级排序）',
    notes=['口径：编号GP-001~062按P0→P1→P2+类别+关联编号排序；验收标准按PC-05；审批按PC-06。'])

w = wbk.create_sheet('分周排期')
# P0按周分解：W1=11-20~11-26, W2=11-27~12-05(保障期), W3=12-06~12-12, W4=12-13~12-20, W5=12-21~01-19
weeks = [('W1','2025-11-20','2025-11-26','P0启动周：全部P0措施签批启动+每日巡查'),
         ('W2','2025-11-27','2025-12-05','P0节点周：P0计划完成日11-27，保障期巡查+日报'),
         ('W3','2025-12-06','2025-12-12','P1启动周：P1措施启动+M3逾期S3恢复'),
         ('W4','2025-12-13','2025-12-20','P1节点周：P1计划完成日12-20清零'),
         ('W5','2025-12-21','2026-01-19','P2节点周：P2计划完成日01-19清零+复发监控')]
rows = [list(x) for x in weeks]
for p in ['P0','P1','P2']:
    rows.append([p, DL[p], DL[p], f'{p}措施{pc.get(p,0)}项计划完成日={DL[p]}，责任部门按PC-04'])
style_sheet(w, ['周期','开始','结束','安排'], rows, [8,12,12,80], '整改计划分周排期',
    notes=['口径：PC-03期限+PC-07里程碑；每周五17:00进度周报。'])

w = wbk.create_sheet('审批与验收规则')
for row in [['项目','内容'],
 ['审批层级','P0→安全委员会；P1→安全总监审批+安全管理部备案；P2→安全管理部备案（PC-06）'],
 ['验收标准','按PC-05分措施类别：M1复评降级+4周无事故；M2控制替换复评；M3复查合格+90天监控；M4根因+90天无复发；M5a~d各有对应标准'],
 ['里程碑','①11-20~12-05大促保障期P0每日巡查+日报；②12-20 P1清零；③01-19 P2清零；④每周五进度周报'],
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
wbk.save(DEL/'安全整改计划.xlsx')
print('deliverable saved')
