#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056166624546600 · 内部控制与审计工作流/制定控制整改计划
场景：内部审计部2025-10完成跨境电商"采购付款/订单履约结算/价格促销运营"
内控专项审计，出具12项缺陷清单（重大3/重要6/一般3，含首次/重复标记与财务
影响估计）。财务法务部须按整改管理办法IC-R01~09制定《内部控制缺陷整改计划》，
提交2025-11-14审计委员会。基准日=审计报告日2025-10-31。

生成 attachments(4份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys
from datetime import date, timedelta
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave73_common as W
import openpyxl
from openpyxl.styles import Alignment

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet

AUDIT_DATE = date(2025, 10, 31)
COMMITTEE_DATE = '2025-11-14'
DEADLINE = {'重大': AUDIT_DATE + timedelta(days=30),
            '重要': AUDIT_DATE + timedelta(days=90),
            '一般': AUDIT_DATE + timedelta(days=180)}
DL_STR = {k: v.isoformat() for k, v in DEADLINE.items()}
print('deadlines:', DL_STR)

# ============ 附件01 内部控制缺陷清单 ============
# (编号, 审计领域, 涉及控制点, 缺陷描述, 初评严重度, 是否重复, 根因分类, 财务影响USD,
#  建议整改方向, 责任部门)
FINDINGS = [
 ('IC-2025-001','采购与付款','PM-01','供应商单笔≥US$10,000付款仅单人复核，未执行双人复核控制','重大','首次','流程缺失',86000,'补充双人复核控制点','供应链中心'),
 ('IC-2025-002','采购与付款','PM-02','供应商生产/经营资质年审逾期未跟踪，2家供应商资质过期仍在下单','重要','重复','监督缺位',12000,'建立资质台账与月度复核','供应链中心'),
 ('IC-2025-003','采购与付款','PM-03','付款审批与采购订单/入库单三单不匹配未系统拦截，抽样发现3笔差异付款','重要','首次','系统控制',45000,'ERP三单匹配校验改造','供应链中心'),
 ('IC-2025-004','采购与付款','PM-04','费用报销无事前预算占用校验，Q3超预算报销US$8,500','一般','首次','流程缺失',8500,'补充事前预算校验控制点','财务法务部'),
 ('IC-2025-005','订单履约与结算','OR-03','平台结算款与ERP收入确认差异超阈值（>0.5%）未触发预警，Q3差异US$152,000','重大','重复','系统控制',152000,'结算对账自动化+差异预警','财务法务部'),
 ('IC-2025-006','订单履约与结算','OR-02','渠道退款率异常订单（>渠道均值2倍）未自动冻结，涉及财务影响估计US$230,000','重要','首次','系统控制',230000,'退款率异常自动冻结规则改造','海外运营中心'),
 ('IC-2025-007','订单履约与结算','OR-06','单笔≥US$500退款审批由客服专员自行办理，未升级复核','重大','首次','人员执行',64500,'收紧退款审批权限+岗前培训','海外运营中心'),
 ('IC-2025-008','订单履约与结算','OR-04','售后工单超SLA未自动升级，Q3超时工单占比12%','重要','首次','监督缺位',18000,'SLA超时自动升级提醒','海外运营中心'),
 ('IC-2025-009','订单履约与结算','OR-05','库存差异月度全仓盘点未执行，Q3仅季度抽盘','一般','重复','制度未更新',22000,'修订盘点制度+补充控制点','海外运营中心'),
 ('IC-2025-010','价格与促销运营','OP-01','促销折扣审批权限未分级，专员可批≥30%折扣','重要','首次','制度未更新',31000,'修订促销审批权限矩阵','品牌营销中心'),
 ('IC-2025-011','价格与促销运营','OP-02','促销价审批未留存比价记录，抽样6单无比价附件','一般','首次','流程缺失',9800,'补充比价留存控制点','品牌营销中心'),
 ('IC-2025-013','IT与系统权限','IT-01','平台卖家账号权限未季度复核，2个离职员工账号未回收','重要','首次','监督缺位',15000,'账号权限季度复核+离职即时回收','财务法务部'),
]

# ============ 附件02 现行控制矩阵 ============
# (控制编号, 控制名称, 所属流程, 控制频率, 责任岗位, 当前状态)
CONTROLS = [
 ('PM-01','供应商付款审批与复核','采购与付款','按单', '采购经理', '存在缺陷'),
 ('PM-02','供应商资质审核','采购与付款','年审', '采购专员', '存在缺陷'),
 ('PM-03','付款-订单-入库三单匹配','采购与付款','按单', '财务共享', '存在缺陷'),
 ('PM-04','费用报销预算占用','采购与付款','按单', '财务共享', '存在缺陷'),
 ('OR-02','退款审批','订单履约与结算','按单', '客服主管', '存在缺陷'),
 ('OR-03','平台结算对账','订单履约与结算','月结', '结算专员', '存在缺陷'),
 ('OR-04','售后工单SLA','订单履约与结算','实时', '客服主管', '有效'),
 ('OR-05','库存盘点','订单履约与结算','月度', '仓储主管', '存在缺陷'),
 ('OR-06','退款审批权限','订单履约与结算','按单', '客服主管', '存在缺陷'),
 ('OR-07','大促客诉补偿审批','订单履约与结算','按单', '客服主管', '有效'),
 ('OP-01','促销折扣审批','价格与促销运营','按活动', '品牌专员', '存在缺陷'),
 ('OP-02','促销价比价留存','价格与促销运营','按活动', '品牌专员', '存在缺陷'),
 ('IT-01','平台账号权限复核','IT与系统权限','季度', 'IT管理员', '存在缺陷'),
 ('IT-02','数据导出审批','IT与系统权限','按次', 'IT管理员', '有效'),
 ('PM-05','采购询价比价','采购与付款','按单', '采购专员', '有效'),
]

# ============ 附件03 整改管理办法 ============
RULES = [
 ['IC-R01','整改时限','以审计报告日2025-10-31为起算日：重大缺陷≤30天（2025-11-30）、重要缺陷≤90天（2026-01-29）、一般缺陷≤180天（2026-04-29）；逾期未完成须书面说明并升级审计委员会','截止日=报告日+对应天数'],
 ['IC-R02','整改措施分类','整改措施分五类：补充控制点/流程重设/系统改造/人员调整/制度修订；每项缺陷须明确措施类型','—'],
 ['IC-R03','严重度复核','财务影响估计≥US$200,000→不得低于重大；US$50,000~200,000→不得低于重要；审计初评与本规则冲突时以本规则上调','按附件01财务影响列复核'],
 ['IC-R04','重复缺陷升级','连续两期审计重复出现的缺陷，严重度上调一级（一般→重要、重要→重大）；已达重大不再上调','附件01"是否重复"列=重复者适用'],
 ['IC-R05','根因-措施匹配','整改措施类型须与根因分类对应：流程缺失→流程重设或补充控制点；系统控制→系统改造（可加补充控制点）；人员执行→人员调整/权限收紧+培训；监督缺位→补充监督控制点；制度未更新→制度修订','映射关系见本表'],
 ['IC-R06','责任上限','单一责任人同时主导整改≤3项；超过3项须拆分责任或授权副职承担','按责任人汇总整改项数'],
 ['IC-R07','验收要求','整改完成后经责任部门自查+内部审计复核；重大缺陷须CFO签字验收；验收通过后方可销号','—'],
 ['IC-R08','里程碑汇报','每月5日前向审计委员会报整改进度；重大缺陷每两周一次；2025-11-08~12-25为大促冻结窗，系统改造类整改的上线排期须避开冻结窗（可在窗前完成开发测试、窗后上线验收）','—'],
 ['IC-R09','资源约束','整改资源以责任部门"本轮可用整改人天"为限；超出须申请追加或调整排期','部门人天见附件04'],
]

# ============ 附件04 责任部门与人力台账 ============
# (部门, 负责人, 副职/可授权人, 编制, 本轮可用整改人天/月, 当前在手整改数)
TEAMS = [
 ('供应链中心','赵鹏','孙立',26,30,1),
 ('财务法务部','周婷','郑楠',12,28,2),
 ('海外运营中心','陈默','高翔',34,40,1),
 ('品牌营销中心','林悦','罗一',22,20,0),
 ('商品中心','吴桐','—',18,15,3),
]
TEAM_MAP = {t[0]: t for t in TEAMS}

# ============ 整改计划计算 ============
SEV_ORDER = {'一般': 0, '重要': 1, '重大': 2}
MEASURE_MAP = {
 '流程缺失': '流程重设+补充控制点',
 '系统控制': '系统改造',
 '人员执行': '人员调整/权限收紧+岗前培训',
 '监督缺位': '补充监督控制点（月度复核/台账）',
 '制度未更新': '制度修订',
}
# 责任人分配：海外运营中心4项拆分 陈默2/高翔2（IC-R06）；其余部门负责人全担
OWNER_ASSIGN = {
 'IC-2025-006': ('陈默',), 'IC-2025-007': ('陈默',),
 'IC-2025-008': ('高翔',), 'IC-2025-009': ('高翔',),
}
EFFORT = {'IC-2025-001':8,'IC-2025-002':6,'IC-2025-003':15,'IC-2025-004':5,
          'IC-2025-005':14,'IC-2025-006':16,'IC-2025-007':6,'IC-2025-008':5,
          'IC-2025-009':10,'IC-2025-010':7,'IC-2025-011':6,'IC-2025-013':6}
MEASURE_DETAIL = {
 'IC-2025-001':'付款≥US$10,000执行双人复核（申请人≠复核人），复核记录留痕',
 'IC-2025-002':'建立供应商资质台账，月度复核到期项，逾期自动冻结下单',
 'IC-2025-003':'ERP付款审批增加PO/入库单三单匹配校验，不匹配自动拦截',
 'IC-2025-004':'费用报销增加事前预算占用校验，超预算须CFO审批',
 'IC-2025-005':'平台结算对账自动化，差异>0.5%自动预警推送财务法务部',
 'IC-2025-006':'退款率>渠道均值2倍订单自动冻结，人工复核后放行',
 'IC-2025-007':'单笔≥US$500退款须客服主管审批；权限收紧+全员岗前培训',
 'IC-2025-008':'售后工单超SLA自动升级至主管，超时率纳入周报',
 'IC-2025-009':'修订盘点制度为月度全仓+季度抽盘，系统生成盘点任务',
 'IC-2025-010':'修订促销审批权限矩阵：折扣<10%专员/<30%主管/≥30%总监',
 'IC-2025-011':'促销价审批须留存≥3家比价记录，否则审批不予通过',
 'IC-2025-013':'平台账号权限季度复核；离职当日回收全部系统权限',
}

def plan_severity(f):
    """IC-R03 + IC-R04 复核后严重度"""
    sev = f[4]; impact = f[7]; repeat = f[5] == '重复'
    # IC-R03 财务影响复核
    if impact >= 200000: floor = '重大'
    elif impact >= 50000: floor = '重要'
    else: floor = '一般'
    if SEV_ORDER[floor] > SEV_ORDER[sev]:
        sev = floor; note = 'IC-R03'
    else:
        note = ''
    # IC-R04 重复升级
    if repeat and SEV_ORDER[sev] < 2:
        sev = {0: '重要', 1: '重大'}[SEV_ORDER[sev]]
        note = (note + '+IC-R04').lstrip('+')
    return sev, note

rows = []
for f in FINDINGS:
    sev, esc = plan_severity(f)
    dept = f[9]
    owners = OWNER_ASSIGN.get(f[0], (TEAM_MAP[dept][1],))
    owner = '、'.join(owners)
    rows.append(dict(id=f[0], area=f[1], ctrl=f[2], desc=f[3], sev0=f[4], repeat=f[5],
                     root=f[6], impact=f[7], suggest=f[8], dept=dept,
                     sev=sev, esc=esc or '—', measure_type=MEASURE_MAP[f[6]],
                     measure=MEASURE_DETAIL[f[0]], owners=list(owners), owner=owner,
                     dl=DL_STR[sev], effort=EFFORT[f[0]],
                     accept='责任部门自查+内审复核' + ('+CFO签字验收' if sev == '重大' else '')))

# IC-R06 校验
from collections import Counter
own_cnt = Counter()
for r in rows:
    for o in r['owners']: own_cnt[o] += 1
assert all(v <= 3 for v in own_cnt.values()), own_cnt
# IC-R09 校验
dept_eff = Counter()
for r in rows: dept_eff[r['dept']] += r['effort']
dept_cap = {t[0]: t[4] for t in TEAMS}
for d, e in dept_eff.items():
    assert e <= dept_cap[d], (d, e, dept_cap[d])

# ============ 附件落盘 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '缺陷清单'
hdr = ['缺陷编号','审计领域','涉及控制点','缺陷描述','初评严重度','是否重复','根因分类','财务影响估计(USD)','建议整改方向','责任部门']
data = [list(f) for f in FINDINGS]
style_sheet(ws, hdr, data, [14,16,10,60,10,8,10,16,30,14],
 '棉朵BloomBaby · 附件01 内部控制缺陷清单（2025年度专项审计，报告日2025-10-31）',
 notes=['口径说明：①财务影响估计=审计测算的潜在损失敞口（USD）；②"是否重复"=连续两期审计是否重复出现；③初评严重度为审计初评，最终严重度按IC-R03/R04复核确定；④编号IC-2025-012经审计复核与IC-2025-005合并处理，不再单列；⑤本表不含整改结论。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_内部控制缺陷清单.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '控制矩阵'
hdr = ['控制编号','控制名称','所属流程','控制频率','责任岗位','当前状态']
data = [list(c) for c in CONTROLS]
style_sheet(ws, hdr, data, [10,30,18,10,12,10],
 '棉朵BloomBaby · 附件02 现行内部控制矩阵（截至2025-10-31）',
 notes=['口径说明：①"存在缺陷"=本次审计识别缺陷的控制点；②"有效"=抽样测试未发现缺陷；③控制编号与附件01缺陷清单"涉及控制点"一一对应。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_现行控制矩阵.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '整改管理办法'
hdr = ['规则编号','规则名称','口径','说明']
data = [list(r) for r in RULES]
style_sheet(ws, hdr, data, [10,18,85,36],
 '棉朵BloomBaby · 附件03 内部控制缺陷整改管理办法 IC-R01~09',
 notes=['说明：①整改时限以审计报告日2025-10-31为起算日；②严重度复核与重复升级为硬性规则；③本办法经审计委员会2025-10-31审议通过。'])
wb.save(os.path.join(ATT, '附件03_整改管理办法与验收标准.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '责任部门台账'
hdr = ['部门','负责人','副职/可授权人','编制','本轮可用整改人天/月','当前在手整改数']
data = [list(t) for t in TEAMS]
style_sheet(ws, hdr, data, [16,10,14,8,20,14],
 '棉朵BloomBaby · 附件04 责任部门与人力台账（截至2025-11-01）',
 notes=['口径说明：①"本轮可用整改人天"为本轮整改计划可分配的资源上限（IC-R09）；②当前在手整改数为既有整改事项，仅供参考不占用本轮额度；③单一责任人同时主导整改≤3项（IC-R06）。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_责任部门与人力台账.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '整改总表'
hdr = ['缺陷编号','审计领域','缺陷摘要','初评严重度','整改后严重度','升级依据','根因','整改措施类型','整改措施','责任部门','责任人','截止日期','预计人天','验收方式']
data = []
for r in rows:
    data.append([r['id'], r['area'], r['desc'][:40]+'…' if len(r['desc'])>40 else r['desc'],
                 r['sev0'], r['sev'], r['esc'], r['root'], r['measure_type'], r['measure'],
                 r['dept'], r['owner'], r['dl'], r['effort'], r['accept']])
style_sheet(ws, hdr, data, [14,16,44,10,10,12,10,16,44,12,10,12,10,24],
 '棉朵BloomBaby · 内部控制缺陷整改计划总表（审计报告日2025-10-31，提交审计委员会2025-11-14）',
 notes=['口径：①整改后严重度按IC-R03（财务影响）与IC-R04（重复升级）复核；②截止日期=报告日+30/90/180天；③责任人按IC-R06拆分（海外运营中心4项由陈默/高翔分担）。'], freeze=4)

ws = wb.create_sheet('里程碑与汇报')
hdr = ['事项','安排','依据']
sev_cnt = Counter(r['sev'] for r in rows)
data = [
 ['整改总体时限','重大5项→2025-11-30；重要5项→2026-01-29；一般2项→2026-04-29','IC-R01'],
 ['月度进度汇报','每月5日前向审计委员会报整改进度（2025-12-05/2026-01-05/02-05/03-05/04-05）','IC-R08'],
 ['重大缺陷专项汇报','重大缺陷每两周一次（2025-11-14/11-28/12-12起）','IC-R08'],
 ['大促冻结窗','2025-11-08~12-25冻结窗内系统改造类整改（IC-003/005/006）上线排期须避开：窗前完成开发测试、窗后上线验收','IC-R08'],
 ['验收销号','整改完成后责任部门自查+内审复核；重大缺陷须CFO签字验收后方可销号','IC-R07'],
 ['逾期处理','逾期未完成须书面说明并升级审计委员会','IC-R01'],
]
style_sheet(ws, hdr, data, [22,90,12],
 '棉朵BloomBaby · 整改里程碑与汇报计划',
 notes=[f'整改后严重度分布：重大{sev_cnt["重大"]}项/重要{sev_cnt["重要"]}项/一般{sev_cnt["一般"]}项（合计{len(rows)}项）。'], freeze=4)

ws = wb.create_sheet('资源汇总')
hdr = ['部门','本轮可用整改人天/月','本轮分配人天','占用率%','责任人','整改项数']
data = []
for t in TEAMS:
    d = t[0]
    items = [r for r in rows if r['dept'] == d]
    if not items: continue
    eff = sum(r['effort'] for r in items)
    owners = sorted(set(o for r in items for o in r['owners']))
    data.append([d, t[4], eff, round(eff/t[4]*100, 1), '、'.join(owners), len(items)])
tot_eff = sum(r['effort'] for r in rows); tot_cap = sum(t[4] for t in TEAMS if any(r['dept']==t[0] for r in rows))
data.append(['合计','—',tot_eff,'—','—',len(rows)])
style_sheet(ws, hdr, data, [16,20,14,10,20,10],
 '棉朵BloomBaby · 整改资源汇总（IC-R09口径）',
 notes=['口径：①分配人天=各缺陷预计整改人天合计；②占用率=分配/可用整改人天；③单一责任人主导整改≤3项（IC-R06已满足）。'], freeze=4)

ws = wb.create_sheet('口径说明')
notes = [
 f'1. 审计报告日{AUDIT_DATE.isoformat()}；整改计划提交审计委员会{COMMITTEE_DATE}；规则依据附件03 IC-R01~09。',
 f'2. 缺陷总数{len(rows)}项：初评重大{sum(1 for r in rows if r["sev0"]=="重大")}、重要{sum(1 for r in rows if r["sev0"]=="重要")}、一般{sum(1 for r in rows if r["sev0"]=="一般")}。',
 f'3. 整改后严重度：重大{sev_cnt["重大"]}、重要{sev_cnt["重要"]}、一般{sev_cnt["一般"]}。升级3项：IC-2025-002（重要+重复→重大，IC-R04）、IC-2025-006（重要+财务影响US$230,000≥20万→重大，IC-R03）、IC-2025-009（一般+重复→重要，IC-R04）。',
 '4. 截止日期：重大2025-11-30/重要2026-01-29/一般2026-04-29（报告日+30/90/180天）。',
 '5. 责任分配：海外运营中心4项缺陷按IC-R06拆分——陈默主导IC-006/007、高翔主导IC-008/009；其余部门负责人全担，单一责任人≤3项。',
 f'6. 资源：本轮分配合计{tot_eff}人天，四部门可用额度内（IC-R09）；大促冻结窗2025-11-08~12-25内系统改造类整改上线排期须避开（IC-R08）。',
 '7. 验收：责任部门自查+内审复核；重大缺陷须CFO签字验收（IC-R07）。',
]
for i, t in enumerate(notes, 1):
    ws.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '内部控制缺陷整改计划.xlsx'))

# ============ derived.json ============
json.dump(dict(
    audit_date=AUDIT_DATE.isoformat(), committee_date=COMMITTEE_DATE,
    deadlines=DL_STR, n_findings=len(rows),
    sev0_cnt=dict(Counter(r['sev0'] for r in rows)),
    sev_cnt=dict(sev_cnt),
    escalations=[dict(id=r['id'], sev0=r['sev0'], sev=r['sev'], esc=r['esc'], impact=r['impact'], repeat=r['repeat']) for r in rows if r['esc'] != '—'],
    rows=[dict(id=r['id'], area=r['area'], sev0=r['sev0'], sev=r['sev'], esc=r['esc'], root=r['root'],
               measure_type=r['measure_type'], dept=r['dept'], owners=r['owners'], owner=r['owner'],
               dl=r['dl'], effort=r['effort'], impact=r['impact'], repeat=r['repeat']) for r in rows],
    dept_effort={d: sum(r['effort'] for r in rows if r['dept']==d) for d in dept_eff},
    dept_cap={d: dept_cap[d] for d in dept_eff},
    owner_cnt=dict(own_cnt), total_effort=tot_eff,
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

print('findings:', len(rows), 'sev0:', dict(Counter(r['sev0'] for r in rows)), 'sev:', dict(sev_cnt))
for r in rows: print(r['id'], r['sev0'],'->',r['sev'], r['esc'], r['dept'], r['owner'], r['dl'], r['effort'],'人天')
print('dept_effort:', dict(dept_eff), 'owner_cnt:', dict(own_cnt))
