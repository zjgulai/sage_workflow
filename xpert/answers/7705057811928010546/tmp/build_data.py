#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057811928010546 · 商家清退工作流/核验商家清退条件（B4·终审核验）
场景：朵芽母婴跨境平台 Dooya，Q4商家清退专项批次QB-2025-EXIT终审阶段，
基准日 2025-11-20。初核（2025-11-01）结论：5家进入终审（4家主动退出+M-1010），
3家排除（M-1023/M-1014/M-1020）。终审按SC-01~08核验清退要件，输出
《Q4清退批次商家清退条件终审核验报告》：终审通过/终审暂缓/不进入终审。

产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
数据源：tmp/wave67_common.py（CQ_SNAP/AGREEMENTS/DEP_APPROVAL/CLEAR_CALC/OBJ_MAP/ARCHIVE/CASE_CLOSE/NOTICE）
"""
import json, os, sys
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave67_common as W
from wave36_common import style_sheet  # noqa: E402

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

PROF = W.PROF
REVIEW = W.REVIEW  # 2025-11-20
FINALISTS = W.FINALISTS          # 5家进入终审
EXCLUDED = W.EXCLUDED            # 3家排除
INIT_CONCL = {  # 初核结论（任务2口径CQ-01~08 @2025-11-01）
    'M-1028': '待清零/待了结·复核后进入清算', 'M-1021': '待清零/待了结·复核后进入清算',
    'M-1019': '待清零/待了结·复核后进入清算', 'M-1015': '待清零/待了结·复核后进入清算',
    'M-1010': '待清零/待了结·复核后进入清算',
    'M-1023': '不予进入清算（否决）', 'M-1014': '不予进入清算（否决）', 'M-1020': '不予进入清算（否决）',
}
INIT_VETO = {
    'M-1023': 'CQ-01处罚未了结(积分45+在办案件)/CQ-04提现冻结/CQ-05资质过期/CQ-06店铺冻结',
    'M-1014': 'CQ-01处罚未了结(积分40)',
    'M-1020': 'CQ-01处罚未了结(积分35)/CQ-04未决扣款争议$1,500',
}

# ============ 终审要件快照（SC判定输入，基准日2025-11-20） ============
# 字段：cq_maintain(资格条件维持)/zero_ok(清零复核)/fund_ok(账务了结)/
#       agr_status/agreement_id/dep_status/dep_gid/calc_id/calc_status/
#       obj_status/case_n/archive_id/archive_date/notice_ok
def _cq_raw(mid):
    """终审日资格原始字段：取CQ快照值（进入终审5家终审日期间无新增处罚/状态变化）"""
    s = W.CQ_SNAP[mid]
    return dict(points=s['points'], open_cases=s['open_cases'], qual_d=s['qual_d'], status=s['status'])

SC_SNAP = {
    'M-1015': dict(**_cq_raw('M-1015'), cq_maintain='通过', zero_rcpt='QJ-2025-51', zero_date='2025-11-03', fund_note='无backlog', fund_date='',
                   agr_status='完整', agr_id='QT-2025-101', dep_status='已批复', dep_gid='GJ-2025-201',
                   calc_id='JS-2025-30', calc_status='已出具', obj_status='无异议',
                   case_n=0, archive_id='DA-2025-401', archive_date='2025-11-06', notice_ok='通过'),
    'M-1019': dict(**_cq_raw('M-1019'), cq_maintain='通过', zero_rcpt='QJ-2025-52', zero_date='2025-11-05', fund_note='无backlog', fund_date='',
                   agr_status='完整', agr_id='QT-2025-102', dep_status='已批复', dep_gid='GJ-2025-202',
                   calc_id='JS-2025-31', calc_status='已出具', obj_status='异议已了结',
                   case_n=0, archive_id='DA-2025-402', archive_date='2025-11-08', notice_ok='通过'),
    'M-1021': dict(**_cq_raw('M-1021'), cq_maintain='通过', zero_rcpt='QJ-2025-53', zero_date='2025-11-06', fund_note='无backlog', fund_date='',
                   agr_status='缺骑缝章·补正中', agr_id='QT-2025-103', dep_status='已批复', dep_gid='GJ-2025-203',
                   calc_id='JS-2025-32', calc_status='已出具', obj_status='无异议',
                   case_n=0, archive_id='DA-2025-403', archive_date='2025-11-09', notice_ok='通过'),
    'M-1028': dict(**_cq_raw('M-1028'), cq_maintain='通过', zero_rcpt='QJ-2025-54', zero_date='2025-11-04', fund_note='无backlog', fund_date='',
                   agr_status='完整', agr_id='QT-2025-104', dep_status='已批复', dep_gid='GJ-2025-204',
                   calc_id='JS-2025-33', calc_status='已出具', obj_status='异议未决',
                   case_n=0, archive_id='DA-2025-404', archive_date='2025-11-07', notice_ok='通过'),
    'M-1010': dict(**_cq_raw('M-1010'), cq_maintain='通过', zero_rcpt='QJ-2025-55', zero_date='2025-11-14', fund_note='ZJ-2025-03', fund_date='2025-11-14',
                   agr_status='完整', agr_id='QT-2025-105', dep_status='审批中', dep_gid='GJ-2025-205',
                   calc_id='JS-2025-34', calc_status='已出具', obj_status='无异议',
                   case_n=0, archive_id='DA-2025-405', archive_date='2025-11-13', notice_ok='通过'),
    'M-1023': dict(**_cq_raw('M-1023'), cq_maintain='不通过', zero_rcpt='未进入终审', zero_date='', fund_note='未进入终审', fund_date='',
                   agr_status='未进入终审', agr_id='', dep_status='未进入终审', dep_gid='',
                   calc_id='', calc_status='未出具', obj_status='未进入终审',
                   case_n=1, archive_id='', archive_date='', notice_ok='不适用'),
    'M-1014': dict(**_cq_raw('M-1014'), cq_maintain='不通过', zero_rcpt='未进入终审', zero_date='', fund_note='未进入终审', fund_date='',
                   agr_status='未进入终审', agr_id='', dep_status='未进入终审', dep_gid='',
                   calc_id='', calc_status='未出具', obj_status='未进入终审',
                   case_n=0, archive_id='', archive_date='', notice_ok='不适用'),
    'M-1020': dict(**_cq_raw('M-1020'), cq_maintain='不通过', zero_rcpt='未进入终审', zero_date='', fund_note='未进入终审', fund_date='',
                   agr_status='未进入终审', agr_id='', dep_status='未进入终审', dep_gid='',
                   calc_id='', calc_status='未出具', obj_status='未进入终审',
                   case_n=0, archive_id='', archive_date='', notice_ok='不适用'),
}

SC_NAME = {
    'SC-01': '资格条件维持', 'SC-02': '订单售后清零', 'SC-03': '资金账务了结',
    'SC-04': '清退协议完备', 'SC-05': '保证金处置审批', 'SC-06': '清算单与异议',
    'SC-07': '数据归档完成', 'SC-08': '通知时限合规',
}

def sc_eval(mid):
    """返回 {SC-0x: 通过/待补正/暂缓/不通过/不适用} + 结论"""
    if mid in EXCLUDED:
        s0 = SC_SNAP[mid]
        sc01 = '通过' if (s0['points'] < 30 and s0['open_cases'] == 0
                          and s0['qual_d'] > 0 and s0['status'] != '冻结') else '不通过'
        return {c: '不适用' for c in SC_NAME} | {'SC-01': sc01}, '不进入终审（维持初核排除）'
    s = SC_SNAP[mid]
    v = {}
    # SC-01 由原始字段判定：积分<30且在办案件=0且资质>0且店铺非冻结
    v['SC-01'] = '通过' if (s['points'] < 30 and s['open_cases'] == 0
                           and s['qual_d'] > 0 and s['status'] != '冻结') else '不通过'
    v['SC-02'] = '通过' if s['zero_rcpt'] not in ('', '未进入终审') else '不通过'
    v['SC-03'] = '通过' if (s['fund_note'] == '无backlog' or s['fund_note'].startswith('ZJ-')) else '不通过'
    v['SC-04'] = '通过' if s['agr_status'] == '完整' else '待补正'
    v['SC-05'] = '通过' if s['dep_status'] == '已批复' else '待批复'
    v['SC-06'] = {'无异议': '通过', '异议已了结': '通过', '异议未决': '暂缓'}.get(s['obj_status'], '不通过')
    v['SC-07'] = '通过' if s['archive_id'] else '不通过'
    v['SC-08'] = s['notice_ok']
    hard_fail = any(v[c] == '不通过' for c in SC_NAME)
    pending = [c for c in SC_NAME if v[c] in ('待补正', '待批复', '暂缓')]
    if hard_fail:
        concl = '不予终审'
    elif pending:
        concl = '终审暂缓·条件补齐后放行'
    else:
        concl = '终审通过'
    return v, concl

EVAL = {mid: sc_eval(mid) for mid in W.OFF_MIDS}

# ============ 附件01 终审商家范围与初核结论 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '终审商家范围'
hdr = ['商家编码', '商家名称', '主营类目', '清退类型', '初核结论', '初核待决/否决项', '终审分组', '终审基准日']
rows = []
for mid in W.OFF_MIDS:
    p = PROF[mid]; o = W.OFF[mid]
    grp = '进入终审' if mid in FINALISTS else '维持排除'
    rows.append([mid, p['name'], p['category'], o['track'], INIT_CONCL[mid],
                 INIT_VETO.get(mid, '—'), grp, REVIEW.isoformat()])
style_sheet(ws, hdr, rows, [10, 15, 12, 10, 26, 60, 10, 12],
            '朵芽Dooya · 附件01 Q4清退批次终审商家范围与初核结论（批次QB-2025-EXIT）',
            notes=['口径说明：①初核基准日=2025-11-01（CQ-01~08资格核验），终审基准日=2025-11-20；②初核结论=待清零/待了结·复核后进入清算的5家在完成清零/了结复核后进入终审；③初核否决3家（M-1023/M-1014/M-1020）不进入终审，本次终审仅复核其排除理由是否维持；④主动退出4家+M-1010（强制清退完成清零后复核进入）。'])
wb.save(os.path.join(ATT, '附件01_终审商家范围与初核结论.xlsx'))

# ============ 附件02 终审要件状态快照 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '终审要件快照'
hdr = ['商家编码', '商家名称', '清退类型', '终审分组', '终审日违规积分', '在办案件数', '资质剩余天数', '店铺状态',
       '清零复核回执编号', '清零复核完成日', '账务了结回执/状态', '账务了结完成日',
       '协议编号', '协议完整性', '保证金审批编号', '保证金审批状态', '清算单编号', '清算单状态',
       '异议状态', '未结案件数', '归档回执编号', '归档完成日', '通知时限核验']
rows = []
for mid in W.OFF_MIDS:
    s = SC_SNAP[mid]; p = PROF[mid]
    rows.append([mid, p['name'], W.OFF[mid]['track'],
                 '进入终审' if mid in FINALISTS else '维持排除',
                 s['points'], s['open_cases'], s['qual_d'], s['status'],
                 s['zero_rcpt'], s['zero_date'], s['fund_note'], s['fund_date'],
                 s['agr_id'], s['agr_status'], s['dep_gid'], s['dep_status'],
                 s['calc_id'], s['calc_status'], s['obj_status'], s['case_n'],
                 s['archive_id'], s['archive_date'], s['notice_ok']])
style_sheet(ws, hdr, rows, [10, 14, 10, 10, 11, 9, 11, 10, 13, 12, 14, 11, 13, 18, 14, 10, 13, 10, 12, 10, 14, 11, 12],
            '朵芽Dooya · 附件02 终审要件状态快照（基准日2025-11-20）',
            notes=['口径说明：①仅进入终审5家的要件字段为实际状态，维持排除3家仅资格原始四列（积分/案件/资质/店铺状态）有值用于复核排除理由，其余要件列标"未进入终审/不适用"；②清零复核回执=未结订单/未完结售后清零复核出具编号与完成日（CQ-02/03口径，编号非空即视为已清零）；③账务了结=在途结算backlog清理完结回执编号或"无backlog"标注（CQ-04口径）；④SC-01资格维持由终审日违规积分/在办案件/资质剩余天数/店铺状态四列判定（积分<30且在办案件=0且资质>0且店铺非冻结）；⑤异议状态：无异议/异议已了结/异议未决；⑥通知时限=冷静期（主动退出7日）或提前通知期（强制清退15日）届满且送达凭证齐全。'])
wb.save(os.path.join(ATT, '附件02_终审要件状态快照.xlsx'))

# ============ 附件03 终审核验规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '终审核验规则'
hdr = ['规则编号', '要件类别', '核验条件', '判定口径', '数据来源', '判定取值']
rules = [
    ('SC-01', '资格维持', '终审日CQ-01/05/06无新增否决：积分<30且在办案件=0、资质剩余>0、店铺状态非冻结', '任一新增否决→资格不维持，不予终审', '附件02积分/案件/资质/店铺四列', '通过/不通过'),
    ('SC-02', '清零复核', '清零复核回执编号非空且完成日≤终审日（未结订单/未完结售后已全部清零）', '无回执→未清零，清零跟踪继续不进入终审放行', '附件02清零复核回执编号/完成日列', '通过/不通过'),
    ('SC-03', '账务了结', '账务了结回执编号非空或标注「无backlog」（在途结算backlog等已清理完结）', '未了结→待了结继续，不进入终审放行', '附件02账务了结回执列', '通过/不通过'),
    ('SC-04', '协议完备', '清退/退出协议双方签署完整（双方盖章+骑缝章）', '缺骑缝章等形式要件→补正中，判待补正；补正完成后方可放行', '附件02协议编号/完整性列、附件01范围', '通过/待补正/不通过'),
    ('SC-05', '保证金审批', '保证金处置申请已获批复', '审批中→待批复；批复驳回→不予终审', '附件02保证金审批列', '通过/待批复/不通过'),
    ('SC-06', '清算与异议', '待结款项清算单已出具；异议状态=无异议或异议已了结', '异议未决→暂缓终审，异议了结后放行；清算单未出具→不予终审', '附件02清算单/异议列、附件04清算台账', '通过/暂缓/不通过'),
    ('SC-07', '数据归档', '商品/交易/买家数据归档回执齐全', '缺归档回执→不予终审', '附件02归档回执列', '通过/不通过'),
    ('SC-08', '通知时限', '冷静期（主动退出7日）或提前通知期（强制清退15日）届满，送达凭证齐全；未结案件=0', '时限未届满或送达缺失→程序不合规；未结案件→不予终审', '附件02通知时限/未结案件列', '通过/不通过'),
]
style_sheet(ws, hdr, rules, [9, 12, 56, 52, 26, 20],
            '朵芽Dooya · 附件03 商家清退条件终审核验规则 SC-01~SC-08（唯一判定依据）',
            notes=['口径说明：①终审基准日=2025-11-20；②SC-04/05/06的非通过档位为流程性待决（待补正/待批复/暂缓），要件补齐后放行，不直接判不予终审；③硬性不通过仅SC-01/02/03/07/08及SC-04/05/06的实质驳回情形；④维持排除商家不适用SC-02~08，仅复核排除理由（SC-01口径）；⑤综合结论：进入终审5家中全部通过→终审通过；存在待补正/待批复/暂缓→终审暂缓·条件补齐后放行；任一硬性不通过→不予终审；排除3家→不进入终审（维持初核排除）。'])
ws2 = wb.create_sheet('判定示例')
hdr2 = ['场景', '要件命中情况', '判定结果', '说明']
rows2 = [
    ('全部通过', 'SC-01~08均通过', '终审通过', '进入清算支付与退出归档环节'),
    ('协议缺骑缝章', 'SC-04=待补正，其余通过', '终审暂缓·条件补齐后放行', '补正完成后放行，不重新核验'),
    ('保证金审批中', 'SC-05=待批复，其余通过', '终审暂缓·条件补齐后放行', '批复后放行'),
    ('清算异议未决', 'SC-06=暂缓，其余通过', '终审暂缓·条件补齐后放行', '异议了结后放行；异议成立则重测清算'),
    ('资格恶化', 'SC-01不通过（新增否决）', '不予终审', '退回清退流程重新评估'),
    ('维持排除', '初核否决3家', '不进入终审', '排除理由维持，不进入终审环节'),
]
style_sheet(ws2, hdr2, rows2, [18, 40, 26, 48], '朵芽Dooya · 附件03 终审判定示例', notes=None)
wb.save(os.path.join(ATT, '附件03_终审核验规则.xlsx'))

# ============ 附件04 清算单与异议台账 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '待结款项清算单'
hdr = ['清算单编号', '商家编码', '商家名称', '出具日期', '应付商家USD', '商家应补缴USD', '异议状态', '清算单状态']
rows = []
calc_map = {r['mid']: r for r in W.CLEAR_CALC}
for mid in FINALISTS:
    r = calc_map[mid]; p = PROF[mid]
    s = W.SETTLE[mid]
    rows.append([r['cid'], mid, p['name'], r['issue'],
                 round(s['cash'], 2) if s['cash'] > 0 else 0.0,
                 round(-s['cash'], 2) if s['cash'] < 0 else 0.0,
                 r['obj'], r['status']])
style_sheet(ws, hdr, rows, [13, 10, 15, 11, 14, 15, 12, 12],
            '朵芽Dooya · 附件04A 待结款项清算单台账（5家进入终审商家）',
            notes=['口径说明：①清算单金额=2025-11-01基准日待结款项测算结果（应付商家=现金净额+保证金返还；商家应补缴=扣款净额为负的情形）；②异议状态取自清算单台账；③异议未决商家清算单状态=异议处理中，异议了结后恢复已出具；④维持排除3家无清算单。'])
ws2 = wb.create_sheet('异议与了结记录')
hdr2 = ['记录编号', '商家编码', '商家名称', '事项类型', '提出/发生日期', '了结日期', '状态', '备注']
rows2 = [
    ['OBJ-2025-01', 'M-1019', PROF['M-1019']['name'], '清算异议', '2025-11-08', '2025-11-12', '已了结',
     '对佣金扣减项提出异议，双方书面确权了结，清算单维持原口径'],
    ['OBJ-2025-02', 'M-1028', PROF['M-1028']['name'], '清算异议', '2025-11-07', '', '未决',
     '对保证金扣减项提出异议，复核超10日未了结，清算单状态=异议处理中'],
    ['ZJ-2025-03', 'M-1010', PROF['M-1010']['name'], '账务了结', '2025-10-30', '2025-11-14', '已了结',
     '在途结算backlog清理完结回执（CQ-04账务待了结项清零）'],
    ['ZJ-2025-04', 'M-1021', PROF['M-1021']['name'], '协议补正', '2025-11-10', '', '补正中',
     '退出协议QT-2025-103缺骑缝章，补正通知已发出待回传'],
]
style_sheet(ws2, hdr2, rows2, [13, 10, 15, 12, 13, 11, 10, 66],
            '朵芽Dooya · 附件04B 异议与了结记录台账',
            notes=['口径说明：①异议未决/补正中/审批中均为终审暂缓事由；②账务了结回执是SC-03判定依据；③无记录商家视为对应要件无异常。'])
wb.save(os.path.join(ATT, '附件04_清算单与异议台账.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '终审核验总表'
hdr = ['商家编码', '商家名称', '清退类型', '初核结论', 'SC-01资格', 'SC-02清零', 'SC-03账务', 'SC-04协议', 'SC-05保证金', 'SC-06清算异议', 'SC-07归档', 'SC-08时限', '终审结论', '暂缓/排除事由']
order = sorted(W.OFF_MIDS, key=lambda m: (0 if EVAL[m][1].startswith('终审通过') else (1 if '暂缓' in EVAL[m][1] else 2), m))
MAP = {'SC-01':'资格','SC-02':'清零','SC-03':'账务','SC-04':'协议','SC-05':'保证金','SC-06':'清算异议','SC-07':'归档','SC-08':'时限'}
rows = []
for mid in order:
    v, concl = EVAL[mid]
    reason = ''
    if '暂缓' in concl:
        reason = '、'.join(f'{MAP[c]}({v[c]})' for c in v if v[c] in ('待补正','待批复','暂缓'))
    elif '排除' in concl:
        reason = INIT_VETO[mid]
    rows.append([mid, PROF[mid]['name'], W.OFF[mid]['track'], INIT_CONCL[mid]] +
                [v[c] for c in ['SC-01','SC-02','SC-03','SC-04','SC-05','SC-06','SC-07','SC-08']] +
                [concl, reason if reason else '—'])
style_sheet(ws, hdr, rows, [10, 14, 10, 22, 9, 9, 9, 9, 10, 11, 9, 9, 22, 44],
            '朵芽Dooya · Q4清退批次商家清退条件终审核验总表（基准日2025-11-20，按结论分组）',
            notes=['口径：判定取值=通过/待补正/待批复/暂缓/不通过/不适用；维持排除3家SC-02~08不适用仅复核SC-01排除理由；结论规则见附件03。'])

ws2 = wb.create_sheet('要件命中明细矩阵')
hdr2 = ['商家编码', '商家名称'] + [f'{c}{SC_NAME[c]}' for c in SC_NAME] + ['待决要件数']
rows2 = []
for mid in W.OFF_MIDS:
    v, concl = EVAL[mid]
    npend = sum(1 for c in v if v[c] in ('待补正','待批复','暂缓'))
    rows2.append([mid, PROF[mid]['name']] + [v[c] for c in SC_NAME] + [npend])
style_sheet(ws2, hdr2, rows2, [10, 15] + [12]*8 + [11],
            '朵芽Dooya · SC-01~08逐商家判定矩阵（8家全量）',
            notes=['口径：矩阵行为判定结果原文；待决要件数=待补正/待批复/暂缓条数。'])

ws3 = wb.create_sheet('排除商家复核')
hdr3 = ['商家编码', '商家名称', '初核否决项', '终审日资格维持核验', '排除理由是否维持', '处置建议']
rows3 = []
for mid in EXCLUDED:
    p = PROF[mid]; s = W.CQ_SNAP[mid]
    rows3.append([mid, p['name'], INIT_VETO[mid],
                  f"积分{s['points']}·在办案件{s['open_cases']}·资质{s['qual_d']}天·店铺{s['status']}",
                  '维持排除',
                  {'M-1023': '维持否决：处罚未了结+提现冻结+资质过期+店铺冻结四重要件未消除，继续冻结清算通道评估',
                   'M-1014': '维持排除：CQ-01积分40未降档，待处罚了结/积分衰减后重新核验',
                   'M-1020': '维持排除：CQ-01积分35+CQ-04争议未决要件未消除，争议了结后重新核验'}[mid]])
style_sheet(ws3, hdr3, rows3, [10, 14, 46, 40, 12, 70],
            '朵芽Dooya · 维持排除3家终审复核（排除理由有效性核验）',
            notes=['口径：排除商家不进入终审环节，本表仅核验初核排除理由在终审日是否仍然成立。'])

ws4 = wb.create_sheet('结论与建议')
from collections import Counter
concl_c = Counter(EVAL[m][1] for m in W.OFF_MIDS)
pass_l = [m for m in W.OFF_MIDS if EVAL[m][1] == '终审通过']
pend_l = [m for m in W.OFF_MIDS if '暂缓' in EVAL[m][1]]
excl_l = [m for m in W.OFF_MIDS if '排除' in EVAL[m][1]]
ins = [
    ['核验范围', 'Q4清退批次8家商家全量；进入终审5家逐项核验SC-01~08，维持排除3家复核排除理由；终审基准日2025-11-20'],
    ['结论分布', f"终审通过{len(pass_l)}家；终审暂缓·条件补齐后放行{len(pend_l)}家；不进入终审（维持排除）{len(excl_l)}家"],
    ['终审通过组', '、'.join(f"{m}{PROF[m]['name']}" for m in pass_l) + '——SC-01~08全部通过，可进入清算支付与退出归档环节'],
    ['终审暂缓组', '、'.join(f"{m}{PROF[m]['name']}" for m in pend_l) + '——M-1021协议缺骑缝章补正中（SC-04待补正）、M-1028清算异议未决（SC-06暂缓）、M-1010保证金处置审批中（SC-05待批复）；要件补齐后放行，无需重新核验'],
    ['排除组', '、'.join(f"{m}{PROF[m]['name']}" for m in excl_l) + '——初核否决理由在终审日全部维持：M-1023四重要件未消除、M-1014积分未降档、M-1020积分+争议未了结；继续留在清退/冻结通道，不进入终审'],
    ['结构性发现', '①终审是程序闸门而非资格重判：5家进入终审者资格条件（SC-01~03）全部维持通过，分流完全由程序要件（协议/审批/异议/归档/时限）决定；②异议未决是唯一资金侧暂缓事由，异议了结（M-1019）不阻断放行；③主动退出商家冷静期与强制清退提前通知期均已届满，程序时限无一超期'],
    ['后续动作', '通过组：签署终审确认书，进入清算支付与数据归档完结；暂缓组：M-1021催补骑缝章、M-1028跟进异议复核（超10日未了结建议升级）、M-1010催办保证金审批，补齐后5个工作日内放行；排除组：维持冻结/清算通道，了结要件后重新走核验流程'],
]
style_sheet(ws4, ['项目', '内容'], ins, [16, 120],
            '朵芽Dooya · 终审核验结论与建议（分析结论）',
            notes=['口径说明：所有判定可由附件01~04按SC-01~08独立复算；终审暂缓不等于不予终审。'])
wb.save(os.path.join(DEL, 'Q4清退批次商家清退条件终审核验报告.xlsx'))

# ============ derived.json ============
json.dump(dict(
    eval={mid: dict(verdicts=EVAL[mid][0], concl=EVAL[mid][1]) for mid in W.OFF_MIDS},
    counts=dict(total=8,
                pass_n=len(pass_l), pend_n=len(pend_l), excl_n=len(excl_l),
                pass_list=pass_l, pend_list=pend_l, excl_list=excl_l),
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
for mid in W.OFF_MIDS:
    v, concl = EVAL[mid]
    pend = [c for c in v if v[c] in ('待补正','待批复','暂缓','不通过')]
    print(mid, PROF[mid]['name'], concl, '| flags:', pend)
