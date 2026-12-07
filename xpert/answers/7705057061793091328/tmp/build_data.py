#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057061793091328 · 内部控制与审计工作流/验证控制整改效果（整改验收复核）
场景：内部审计部于2026-02-25对2025年度跨境电商内控专项审计12项缺陷整改进行验收复核。
整改后严重度重大5项（截止2025-11-30）+重要5项（截止2026-01-29）已到验收期；
一般2项（截止2026-04-29）未到期列"在途"。须按《整改验收规则》VR-01~08输出
《内部控制整改验收复核报告》。与 wave_73 整改计划（IC-R01~09）同宇宙。

生成 attachments(4份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys
from datetime import date
from collections import Counter
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave74_common as W
import openpyxl
from openpyxl.styles import Alignment

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet

VDATE = date(2026, 2, 25)          # 验收复核基准日
FREEZE_S, FREEZE_E = W.FREEZE_START, W.FREEZE_END

# ============ 附件01 整改计划总表（12项，wave_74 宇宙） ============
plan_rows = []
for f in W.FINDINGS:
    fid = f[0]
    plan_rows.append([fid, f[1], f[2], f[3][:46]+'…' if len(f[3])>46 else f[3],
                      W.FINAL_SEV[fid], W.MEASURE_TYPE[fid], W.MEASURE[fid],
                      f[9], W.OWNER[fid], W.DEADLINE_STR[W.FINAL_SEV[fid]],
                      W.EFFORT[fid],
                      '责任部门自查+内审复核' + ('+CFO签字验收' if W.FINAL_SEV[fid]=='重大' else '')])

# ============ 附件02 整改完成与验收台账 ============
# (编号, 计划完成, 实际完成, 证据份数, 证据编号, 自查, 抽查, CFO, 系统上线, 备注)
DONE = {
 'IC-2025-001':('2025-11-25','2025-11-20',3,'EV-001/002/003','通过','通过','是','—','按期完成'),
 'IC-2025-002':('2025-12-05','2025-12-08',1,'EV-004','通过','通过','是','—','逾期8天，证据仅1份'),
 'IC-2025-003':('2026-01-20','2026-01-20',2,'EV-005/006','通过','通过','不适用','2026-01-10','窗后上线，按期完成'),
 'IC-2025-004':('2026-03-15','—',0,'—','—','不适用','不适用','—','在途，预计2026-03完成，进度60%'),
 'IC-2025-005':('2026-01-05','2026-01-05',3,'EV-007/008/009','通过','通过','是','2025-12-26','冻结窗后上线，顺延36天'),
 'IC-2025-006':('2026-01-08','2026-01-08',2,'EV-010/011','通过','不通过','是','2025-12-20','冻结窗内上线+抽查不通过'),
 'IC-2025-007':('2025-11-18','2025-11-18',2,'EV-012/013','通过','通过','是','—','按期完成'),
 'IC-2025-008':('2026-01-25','2026-02-02',1,'EV-014','通过','通过','不适用','—','逾期4天，证据仅1份'),
 'IC-2025-009':('2026-01-25','2026-02-20',2,'EV-015/016','通过','不通过','不适用','—','逾期22天+抽查不通过'),
 'IC-2025-010':('2026-01-15','2026-01-15',3,'EV-017/018/019','通过','通过','不适用','—','按期完成'),
 'IC-2025-011':('2026-03-01','—',0,'—','—','不适用','不适用','—','在途，预计2026-03完成，进度40%'),
 'IC-2025-013':('2026-01-25','2026-01-25',2,'EV-020/021','通过','通过','不适用','—','按期完成'),
}

# ============ 附件03 验收规则 VR-01~08 ============
RULES = [
 ['VR-01','验收范围与基准日','验收复核基准日2026-02-25；整改后严重度=重大（截止2025-11-30）与重要（截止2026-01-29）共10项已到验收期，执行验收复核；严重度=一般（截止2026-04-29）共2项未到期，列"在途"不验收','—'],
 ['VR-02','按期判定','逾期天数=实际完成提交日期−整改截止日期（负值或0=按期）；逾期>15天→退回整改；逾期≤15天→记录逾期天数但不直接否决；未完成且未到期→在途','按附件02实际完成列复核'],
 ['VR-03','证据完整性','每项整改须提交≥2份整改证据（配置记录/测试记录/制度文件/培训记录/上线凭证）；=1份→限期补正（补正期7天）；=0份→退回整改','按附件02证据份数列判定'],
 ['VR-04','有效性抽查','内审对每项整改执行有效性抽查，结果=不通过→退回整改；=通过/不适用→通过此项','按附件02内审抽查列判定'],
 ['VR-05','重大缺陷双确认','重大缺陷须CFO签字=是+内审复核通过；缺CFO签字→限期补正（补签期7天）；一般/重要缺陷CFO签字列填"不适用"','按附件02CFO签字列判定'],
 ['VR-06','冻结窗合规','系统改造类整改（措施类型=系统改造）整改截止日期落在2025-11-08~12-25冻结窗内、因冻结窗无法按期上线的，其逾期天数不按VR-02逾期判定，记为冻结窗顺延天数=实际完成日−整改截止日；但上线日期落在冻结窗内→退回整改（须窗后重新验证）','按附件02系统上线日期列判定'],
 ['VR-07','验收结论四档','结论分四档：验收通过（销号）/限期补正（≤7天补正期，补正后复核）/退回整改（重新整改并再次验收）/在途；判定优先级：退回整改（VR-02逾期>15天、VR-03证据=0、VR-04抽查不通过、VR-06窗内上线任一成立）>限期补正（VR-03证据=1、VR-05缺CFO签字）>验收通过；多项不满足取最重','—'],
 ['VR-08','汇报合规与报告','月度进度汇报每月5日前、重大缺陷双周报按IC-R08节奏提交；汇报逾期不改变单项验收结论，但列入管理关注项；复核报告须含逐项验收结论、逾期天数、证据缺口、后续跟踪','按附件04汇报记录核对'],
]

# ============ 附件04 里程碑汇报记录 ============
REPORTS = [
 ['月度进度汇报','2025-12-05','2025-12-05','否','全12项整改进度'],
 ['月度进度汇报','2026-01-05','2026-01-05','否','全12项整改进度'],
 ['月度进度汇报','2026-02-05','2026-02-05','否','全12项整改进度'],
 ['重大缺陷双周报','2025-11-14','2025-11-14','否','重大5项整改进度'],
 ['重大缺陷双周报','2025-11-28','2025-11-28','否','重大5项整改进度'],
 ['重大缺陷双周报','2025-12-12','2025-12-12','否','重大5项整改进度'],
 ['重大缺陷双周报','2025-12-26','2025-12-26','否','重大5项整改进度'],
 ['重大缺陷双周报','2026-01-09','2026-01-12','是','重大5项整改进度','逾期3天'],
 ['重大缺陷双周报','2026-01-23','2026-01-23','否','重大5项整改进度'],
 ['重大缺陷双周报','2026-02-06','2026-02-06','否','重大5项整改进度'],
]

# ============ 验收判定 ============
def d(s):
    if s in ('—', None, ''): return None
    y, m, dd = map(int, s.split('-')); return date(y, m, dd)

def evaluate(fid):
    """返回 dict: 结论/逾期天数/顺延天数/命中规则/说明"""
    sev = W.FINAL_SEV[fid]
    dl = W.DEADLINE[sev]
    plan = d(DONE[fid][0]); actual = d(DONE[fid][1])
    actual_s, ev_n, ev_ids, self_c, sample, cfo, go_live, memo = DONE[fid][1:]
    if sev == '一般':
        return dict(fid=fid, sev=sev, concl='在途', overdue=0, defer=0,
                    rules='VR-01', note='未到验收期（截止2026-04-29），列在途不验收',
                    ev_n=0, sample='不适用', cfo='不适用')
    # VR-02 逾期
    overdue = (actual - dl).days if actual else None
    is_sys = fid in W.SYS_CHANGE
    # VR-06 冻结窗：截止日落在冻结窗内的系统改造类，逾期不按VR-02判定（记顺延）
    in_window = False; defer_exempt = False
    if is_sys and go_live != '—':
        gl = d(go_live)
        if FREEZE_S <= gl <= FREEZE_E:
            in_window = True
    if is_sys and dl <= FREEZE_E and overdue is not None and overdue > 0:
        defer_exempt = True   # 截止日在冻结窗内/之前，逾期属冻结窗顺延
    over15 = (overdue is not None and overdue > 15 and not defer_exempt)
    # VR-03 证据
    ev_issue = 'ok'
    if actual is None: ev_issue = 'na'
    elif ev_n == 0: ev_issue = 'reject'
    elif ev_n == 1: ev_issue = 'correct'
    # VR-04 抽查
    sample_fail = (sample == '不通过')
    # VR-05 CFO
    cfo_missing = (sev == '重大' and cfo != '是')
    # 判定优先级
    if over15 or ev_issue == 'reject' or sample_fail or in_window:
        concl = '退回整改'
    elif ev_issue == 'correct' or cfo_missing:
        concl = '限期补正'
    else:
        concl = '验收通过'
    defer_days = overdue if (defer_exempt and overdue and overdue > 0) else 0
    hits = []
    if over15: hits.append('VR-02逾期>15天')
    if ev_issue == 'reject': hits.append('VR-03证据=0')
    if ev_issue == 'correct': hits.append('VR-03证据=1份')
    if sample_fail: hits.append('VR-04抽查不通过')
    if cfo_missing: hits.append('VR-05缺CFO签字')
    if in_window: hits.append('VR-06冻结窗内上线')
    if defer_exempt: hits.append(f'VR-06原始逾期{overdue}天属冻结窗顺延（豁免VR-02判定）')
    if overdue is not None and overdue > 0 and not defer_exempt and not over15:
        hits.append(f'VR-02逾期{overdue}天(≤15)')
    note = '；'.join(hits) if hits else '各项检查通过'
    return dict(fid=fid, sev=sev, concl=concl,
                overdue=(0 if defer_exempt else (overdue if overdue and overdue > 0 else 0)),
                defer=defer_days, rules='、'.join(sorted(set(h[0:5] for h in hits))) or 'VR-02~06',
                note=note, ev_n=ev_n, sample=sample, cfo=cfo)

results = [evaluate(fid) for fid in W.FINDING_IDS]
concl_cnt = Counter(r['concl'] for r in results)
print('验收结论:', dict(concl_cnt))
for r in results: print(r['fid'], r['sev'], '->', r['concl'], '|', r['note'])

# ============ 附件落盘 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '整改计划总表'
hdr = ['缺陷编号','审计领域','涉及控制点','缺陷摘要','整改后严重度','整改措施类型','整改措施','责任部门','责任人','整改截止日期','预计人天','验收方式']
style_sheet(ws, hdr, plan_rows, [13,15,10,50,10,16,52,12,9,13,9,30],
 '棉朵BloomBaby · 附件01 内部控制缺陷整改计划总表（2025年度专项审计，报告日2025-10-31）',
 notes=['口径说明：①整改后严重度按IC-R03/R04复核；②截止日期=报告日+30/90/180天；③本表为整改计划基线，验收以附件02台账与VR-01~08为准。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_内部控制缺陷整改计划总表.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '整改完成台账'
hdr = ['缺陷编号','整改后严重度','责任部门','责任人','整改截止日期','计划完成日期','实际完成提交日期','证据份数','证据清单编号','责任部门自查','内审抽查结果','CFO签字','系统上线日期','备注']
data = []
for fid in W.FINDING_IDS:
    f = W.finding_row(fid)
    dd = DONE[fid]
    data.append([fid, W.FINAL_SEV[fid], f[9], W.OWNER[fid], W.DEADLINE_STR[W.FINAL_SEV[fid]],
                 dd[0], dd[1], dd[2], dd[3], dd[4], dd[5], dd[6], dd[7], dd[8]])
style_sheet(ws, hdr, data, [13,10,12,9,13,12,15,9,20,11,12,9,13,26],
 '棉朵BloomBaby · 附件02 内部控制缺陷整改完成与验收台账（截至2026-02-25）',
 notes=['口径说明：①"实际完成提交日期"=责任部门提交整改完成及证据的日期；②"证据份数"=整改证据数量（配置/测试/制度/培训/上线凭证）；③"内审抽查结果"=内审有效性抽查结论；④"CFO签字"仅重大缺陷适用，一般/重要填"不适用"；⑤"系统上线日期"仅系统改造类整改填写；⑥在途项实际完成/证据/抽查/CFO均为"—"或"不适用"。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_整改完成与验收台账.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '验收规则'
hdr = ['规则编号','规则名称','口径','说明']
data = [list(r) for r in RULES]
style_sheet(ws, hdr, data, [10,20,88,32],
 '棉朵BloomBaby · 附件03 内部控制整改验收规则 VR-01~08',
 notes=['说明：①验收复核基准日2026-02-25；②结论四档与判定优先级为硬性规则（VR-07）；③本规则经审计委员会2026-02-20审议通过。'])
wb.save(os.path.join(ATT, '附件03_整改验收规则.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '汇报记录'
hdr = ['报告类型','应报日期','实际提交日期','是否逾期','覆盖范围','备注']
data = [list(r) for r in REPORTS]
style_sheet(ws, hdr, data, [16,12,13,9,24,14],
 '棉朵BloomBaby · 附件04 整改里程碑汇报记录（2025-11~2026-02）',
 notes=['口径说明：①月度进度汇报每月5日前、重大缺陷双周报按IC-R08节奏；②"是否逾期"=实际提交日晚于应报日；③汇报逾期不改变单项验收结论（VR-08），列入管理关注项。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_里程碑汇报记录.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '验收结论总表'
hdr = ['缺陷编号','审计领域','涉及控制点','整改后严重度','整改截止日期','实际完成日期','逾期天数','顺延天数','证据份数','内审抽查','CFO签字','验收结论','判定依据']
data = []
for r in results:
    fid = r['fid']; f = W.finding_row(fid); dd = DONE[fid]
    data.append([fid, f[1], f[2], r['sev'], W.DEADLINE_STR[r['sev']], dd[1],
                 r['overdue'] if r['overdue'] else '—', r['defer'] if r['defer'] else '—',
                 dd[2] if dd[2] else '—', dd[5], dd[6] if r['sev']=='重大' else '不适用',
                 r['concl'], r['note']])
style_sheet(ws, hdr, data, [13,15,10,10,13,13,9,9,9,10,9,10,44],
 '棉朵BloomBaby · 内部控制整改验收复核报告·验收结论总表（基准日2026-02-25）',
 notes=['口径：①验收结论按VR-07四档判定；②逾期天数=实际完成−截止（VR-02）；③顺延天数=冻结窗豁免的逾期天数（VR-06）；④判定依据列示命中规则。'], freeze=4)

ws = wb.create_sheet('汇总统计')
hdr = ['验收结论','项数','缺陷编号','占验收范围(10项)比例']
data = [
 ['验收通过（销号）', sum(1 for r in results if r['concl']=='验收通过'),
  '、'.join(r['fid'] for r in results if r['concl']=='验收通过'),
  f"{sum(1 for r in results if r['concl']=='验收通过')}/10"],
 ['限期补正', sum(1 for r in results if r['concl']=='限期补正'),
  '、'.join(r['fid'] for r in results if r['concl']=='限期补正'),
  f"{sum(1 for r in results if r['concl']=='限期补正')}/10"],
 ['退回整改', sum(1 for r in results if r['concl']=='退回整改'),
  '、'.join(r['fid'] for r in results if r['concl']=='退回整改'),
  f"{sum(1 for r in results if r['concl']=='退回整改')}/10"],
 ['在途（未到期）', sum(1 for r in results if r['concl']=='在途'),
  '、'.join(r['fid'] for r in results if r['concl']=='在途'), '—（一般2项未到期）'],
]
style_sheet(ws, hdr, data, [18,8,60,20],
 '棉朵BloomBaby · 内部控制整改验收复核报告·汇总统计',
 notes=[f'验收范围=重大5+重要5=10项（VR-01）；在途=一般2项（截止2026-04-29）；合计12项。'], freeze=4)

ws = wb.create_sheet('逾期与顺延清单')
hdr = ['缺陷编号','整改后严重度','整改截止日期','实际完成日期','逾期天数','顺延天数','逾期/顺延原因','处理']
data = []
for r in results:
    if r['overdue'] or r['defer']:
        fid = r['fid']; dd = DONE[fid]
        reason = '系统改造类冻结窗顺延（VR-06豁免逾期）' if r['defer'] else '整改提交晚于截止日期'
        data.append([fid, r['sev'], W.DEADLINE_STR[r['sev']], dd[1],
                     r['overdue'] if r['overdue'] else '—', r['defer'] if r['defer'] else '—',
                     reason, r['concl'] + ('（' + r['note'] + '）' if r['note'] != '各项检查通过' else '')])
style_sheet(ws, hdr, data, [13,10,13,13,9,9,34,40],
 '棉朵BloomBaby · 内部控制整改验收复核报告·逾期与顺延清单',
 notes=['口径：①逾期天数>15天→退回整改（VR-02）；②冻结窗顺延不按逾期但记录顺延天数（VR-06）；③本表仅列示存在逾期或顺延的项。'], freeze=4)

ws = wb.create_sheet('后续跟踪')
hdr = ['事项','涉及缺陷','要求','时限','依据']
data = [
 ['限期补正','IC-2025-002/008','补交整改证据至≥2份并复核','7天（2026-03-04前）','VR-03'],
 ['退回整改','IC-2025-006','冻结窗内上线控制须窗后重新验证+修正退款率阈值配置','重新整改后再次验收','VR-04/VR-06'],
 ['退回整改','IC-2025-009','逾期22天整改须重新执行并补抽查证据','重新整改后再次验收','VR-02/VR-04'],
 ['在途跟踪','IC-2025-004/011','一般缺陷2026-04-29到期前完成整改并提交验收','2026-04-29','VR-01'],
 ['管理关注','汇报记录','2026-01-09重大双周报逾期3天（2026-01-12提交），纳入管理关注','持续','VR-08'],
]
style_sheet(ws, hdr, data, [14,20,60,26,10],
 '棉朵BloomBaby · 内部控制整改验收复核报告·后续跟踪',
 notes=['口径：退回整改项须重新整改并再次验收；限期补正项补正后复核通过方可销号。'], freeze=4)

ws = wb.create_sheet('口径说明')
notes = [
 f'1. 验收复核基准日{VDATE.isoformat()}；验收范围=重大5项（截止2025-11-30）+重要5项（截止2026-01-29）=10项；一般2项（截止2026-04-29）未到期列在途（VR-01）。',
 f'2. 验收结论：验收通过{concl_cnt["验收通过"]}项、限期补正{concl_cnt["限期补正"]}项、退回整改{concl_cnt["退回整改"]}项、在途{concl_cnt["在途"]}项。',
 '3. 退回整改2项：IC-2025-006（逾期39天属冻结窗顺延不按VR-02判定，但上线2025-12-20落冻结窗内+抽查不通过，VR-04/VR-06双重理由）、IC-2025-009（逾期22天>15天+抽查不通过，VR-02/VR-04双重理由）。',
 '4. 限期补正2项：IC-2025-002（逾期8天+证据仅1份）、IC-2025-008（逾期4天+证据仅1份），补正期7天。',
 '5. 冻结窗顺延：IC-2025-005系统改造类上线2025-12-26（窗后），完成2026-01-05，顺延36天按VR-06不按逾期，验收通过。',
 '6. 逾期记录：IC-2025-002逾期8天、IC-2025-008逾期4天（均≤15天，不直接否决，VR-02）；IC-2025-009逾期22天>15天（VR-02）。',
 '7. 汇报合规：月报3期均按期；重大双周报7期中2026-01-09应报实际2026-01-12提交逾期3天，列入管理关注（VR-08，不改变验收结论）。',
 '8. 重大缺陷CFO签字5项齐全（VR-05）；证据份数≥2项8项、=1项2项（IC-002/008）。',
]
for i, t in enumerate(notes, 1):
    ws.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '内部控制整改验收复核报告.xlsx'))

# ============ derived.json ============
json.dump(dict(
    vdate=VDATE.isoformat(), n_total=len(results),
    concl_cnt=dict(concl_cnt),
    results=[dict(fid=r['fid'], sev=r['sev'], concl=r['concl'], overdue=r['overdue'],
                  defer=r['defer'], note=r['note'], ev_n=r['ev_n'], sample=r['sample'], cfo=r['cfo']) for r in results],
    overdue_list=[dict(fid=r['fid'], overdue=r['overdue'], defer=r['defer']) for r in results if r['overdue'] or r['defer']],
    report_late=[r for r in REPORTS if r[3]=='是'],
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('derived.json written')
