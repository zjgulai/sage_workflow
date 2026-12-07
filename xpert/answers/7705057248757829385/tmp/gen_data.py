#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057248757829385 · 退换货与退款工作流/更新售后处理状态
场景：2025-11-05 18:00快照，26张售后工单待按状态流转规则推进。
产出：attachments 4份 + deliverables 1份 + tmp/derived.json
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import openpyxl
from xlsx_common import write_title, style_header, autowidth, wrap_all
import wave32_common as W
from datetime import datetime

BASE = '/Users/pray/project/xpert/answers/7705057248757829385'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

D = W.build_all()
OMAP = {o['order_no']: o for o in D['orders']}
SNAP = datetime(2025, 11, 5, 18, 0)
CH_FULL = {'AMZ-US':'Amazon US','AMZ-DE':'Amazon DE','AMZ-UK':'Amazon UK',
           'TT-US':'TikTok Shop US','TT-UK':'TikTok Shop UK','ML-MX':'MercadoLibre MX',
           'SF-US':'Shopify US','SF-EU':'Shopify EU'}
SLA_H = {'仅退款': 48, '退货退款': 120, '换货': 72}
TYPES = {'仅退款':'退款','退货退款':'退货+退款','换货':'换货'}

# (order_no, type, cur_status, submit, event, evidence_ok, review_dec, ship_back, qc, refund_exec, note)
CASES = [
 ('AMZ-US-251029-004','仅退款','退款处理中','2025-11-03 09:20','退款执行',1,None,None,None,'成功','全额退款已到账'),
 ('AMZ-DE-251029-006','退货退款','待质检','2025-10-30 14:05','质检完成',1,None,'已签收','合格',None,'退货签收后质检通过'),
 ('TT-US-251028-011','换货','已提交','2025-11-04 20:15','证据提交',1,None,None,None,None,'退货视频+照片已传'),
 ('TT-UK-251029-011','仅退款','待审核','2025-11-01 11:40','审核完成',1,'拒绝',None,None,None,'理由：超退货期'),
 ('ML-MX-251029-013','退货退款','退货运输中','2025-11-02 16:30','退货签收',1,None,'已签收',None,None,'墨西哥城转运仓签收'),
 ('SF-US-251028-021','仅退款','已提交','2025-11-05 09:10','证据提交',0,None,None,None,None,'仅文字描述无凭证'),
 ('SF-EU-251029-015','仅退款','退款处理中','2025-11-04 08:55','退款执行',1,None,None,None,'失败','Stripe退款被拒'),
 ('AMZ-US-251029-001','退货退款','待寄回','2025-11-03 15:45','买家已发货',1,None,'运输中',None,None,'买家已寄出退货包裹'),
 ('AMZ-UK-251030-005','换货','换货处理中','2025-11-04 10:20','换货发货',1,'通过',None,None,None,'替换件已出库'),
 ('TT-US-251029-010','仅退款','待审核','2025-11-04 13:00','审核完成',1,'通过',None,None,None,'质量问题属实'),
 ('ML-MX-251028-017','退货退款','待质检','2025-10-31 09:30','质检完成',1,None,'已签收','不合格',None,'二次包装破损'),
 ('SF-US-251029-014','退货退款','已提交','2025-11-05 11:25','证据提交',1,None,None,None,None,'照片+物流单号齐全'),
 ('AMZ-DE-251028-006','仅退款','待补充材料','2025-11-02 17:40','补充材料提交',1,None,None,None,None,'补传发票与实物照'),
 ('AMZ-UK-251028-009','退货退款','待补充材料','2025-10-30 08:15','补充超时',1,None,None,None,None,'72h未补充退货物流凭证'),
 ('TT-UK-251031-002','仅退款','退款处理中','2025-11-04 19:05','退款执行',1,None,None,None,'成功','TikTok退款已释放'),
 ('ML-MX-251030-008','换货','已提交','2025-11-05 07:50','证据提交',1,None,None,None,None,'尺码不合适换货申请'),
 ('SF-EU-251028-023','仅退款','待审核','2025-11-04 15:35','审核完成',1,'需补充',None,None,None,'需补充商品SN照片'),
 ('AMZ-US-251028-002','换货','待审核','2025-11-04 09:15','审核完成',1,'通过',None,None,None,'颜色与页面描述不符'),
 ('TT-US-251030-006','退货退款','退货运输中','2025-10-30 12:00','无新事件-例行巡检',1,None,'运输中',None,None,'退货包裹运输超5天'),
 ('AMZ-DE-251029-005','仅退款','已退款','2025-11-01 10:30','无新事件-例行巡检',1,None,None,None,None,'终态工单例行巡检'),
 ('ML-MX-251021-006','退货退款','退款处理中','2025-11-03 18:20','退款执行',1,None,None,None,'失败','Mercado Pago退款失败'),
 ('SF-US-251031-004','仅退款','待审核','2025-11-05 10:40','审核完成',1,'通过',None,None,None,'少发1件属实'),
 ('AMZ-UK-251029-008','退货退款','待质检','2025-11-03 11:15','质检完成',1,None,'已签收','合格',None,'退货完好可二次销售'),
 ('TT-UK-251028-015','换货','换货处理中','2025-10-30 14:50','无新事件-例行巡检',1,'通过',None,None,None,'换货件6天未更新物流'),
 ('SF-EU-251031-005','仅退款','已提交','2025-11-05 14:30','证据提交',1,None,None,None,None,'质量问题照片齐全'),
 ('SF-US-251028-020','退货退款','待审核','2025-11-04 16:20','审核完成',1,'通过',None,None,None,'婴儿床五金件断裂属实'),
]
assert len(CASES) == 26

# ================= 流转规则 =================
RULES = [
 ('T-01','已提交','证据提交','证据齐全(evidence_ok=1)','待审核','系统自动'),
 ('T-02','已提交','证据提交','证据缺失(evidence_ok=0)','已驳回-证据不足(可重提)','系统自动'),
 ('T-03','待审核','审核完成','审核通过 且 类型=仅退款','退款处理中','客服审核'),
 ('T-04','待审核','审核完成','审核通过 且 类型=退货退款','待寄回','客服审核'),
 ('T-05','待审核','审核完成','审核通过 且 类型=换货','换货处理中','客服审核'),
 ('T-06','待审核','审核完成','审核拒绝','已拒绝(可申诉7天)','客服审核'),
 ('T-07','待审核','审核完成','需补充材料','待补充材料','客服审核'),
 ('T-08','待补充材料','补充材料提交','材料齐全(evidence_ok=1)','待审核','系统自动'),
 ('T-09','待补充材料','补充超时','超时>72h未补充','已关闭-超时未补充','系统自动'),
 ('T-10','待寄回','买家已发货','退货物流已揽收','退货运输中','系统自动'),
 ('T-11','退货运输中','退货签收','仓库签收退货','待质检','系统自动'),
 ('T-12','待质检','质检完成','质检合格(qc=合格)','退款处理中','质检仓'),
 ('T-13','待质检','质检完成','质检不合格(qc=不合格)','已关闭-质检不合格(退回买家)','质检仓'),
 ('T-14','退款处理中','退款执行','退款成功(refund_exec=成功)','已退款','财务退款'),
 ('T-15','退款处理中','退款执行','退款失败(refund_exec=失败)','退款异常-升级财务','财务退款'),
 ('T-16','换货处理中','换货发货','换货件已出库发货','换货已发货','仓储发货'),
 ('T-17','任意非终态','无新事件-例行巡检','工单时长>SLA','状态不变，标记逾期','系统巡检'),
 ('T-18','终态(已退款/已关闭/已拒绝/已驳回)','任意事件','无适用流转','终态不更新','系统'),
]
TERMINAL = {'已退款','已关闭-超时未补充','已拒绝(可申诉7天)','已驳回-证据不足(可重提)','已关闭-质检不合格(退回买家)'}

def hours_open(sub): return round((SNAP - datetime.strptime(sub, '%Y-%m-%d %H:%M')).total_seconds()/3600, 1)
def sla_flag(tp, h):
    sla = SLA_H[tp]
    if h > sla: return '逾期', sla
    if h > 0.8*sla: return '临期', sla
    return '正常', sla

def evaluate(c):
    ono, tp, cur, sub, ev, evk, rdec, ship, qc, rex, note = c
    o = OMAP[ono]; h = hours_open(sub); flag, sla = sla_flag(tp, h)
    new = cur; rule = 'T-17' if flag == '逾期' and ev == '无新事件-例行巡检' else None
    # 终态优先
    if cur in TERMINAL or cur.startswith('已关闭') or cur.startswith('已拒绝') or cur.startswith('已驳回'):
        new, rule = cur, 'T-18'
    else:
        # 逐规则匹配
        for rid, cs, cev, cf, ns, who in RULES:
            if rid in ('T-17','T-18'): continue
            if cs != cur or cev != ev: continue
            conds = cf
            ok = True
            if 'evidence_ok=1' in conds and not evk: ok = False
            if 'evidence_ok=0' in conds and evk: ok = False
            if 'qc=合格' in conds and qc != '合格': ok = False
            if 'qc=不合格' in conds and qc != '不合格': ok = False
            if 'refund_exec=成功' in conds and rex != '成功': ok = False
            if 'refund_exec=失败' in conds and rex != '失败': ok = False
            if '审核通过' in conds:
                if rdec != '通过' or tp not in conds: ok = False
                if '类型=仅退款' in conds and tp != '仅退款': ok = False
                if '类型=退货退款' in conds and tp != '退货退款': ok = False
                if '类型=换货' in conds and tp != '换货': ok = False
            if '审核拒绝' in conds and rdec != '拒绝': ok = False
            if '需补充材料' in conds and rdec != '需补充': ok = False
            if '超时>72h' in conds and not (h > 72): ok = False
            if '退货物流已揽收' in conds and ship not in ('运输中','已签收'): ok = False
            if '仓库签收退货' in conds and ship != '已签收': ok = False
            if '换货件已出库发货' in conds and ev != '换货发货': ok = False
            if ok:
                new, rule = ns, rid; break
        else:
            rule = 'T-17'  # 无新事件巡检
    # 逾期巡检：状态不变+逾期标记（T-17语义：对任意非终态活跃工单生效）
    sla_tag = ''
    if flag == '逾期' and new == cur and ev == '无新事件-例行巡检' and rule != 'T-18':
        sla_tag = '逾期-状态不变'; rule = 'T-17'
    elif flag == '逾期' and ev != '无新事件-例行巡检':
        sla_tag = '逾期-仍流转'   # 流转优先，逾期另行标记
    return dict(case_no=f'AS-{ono[-9:]}', order_no=ono, ch=o['ch'], ch_full=CH_FULL[o['ch']],
                paid=o['paid'], ccy=o['ccy'], cstatus=o['channel_status'], tp=tp, tp_full=TYPES[tp],
                cur=cur, new=new, rule=rule, event=ev, submit=sub, hours=h, sla=sla,
                sla_flag=flag, sla_tag=sla_tag, note=note,
                facts=dict(evidence_ok=evk, review_dec=rdec, ship_back=ship, qc=qc, refund_exec=rex))

RESULTS = [evaluate(c) for c in CASES]

# ================= 附件01 售后工单清单 =================
def build_att01():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '售后工单清单'
    write_title(ws, '售后工单清单（快照2025-11-05 18:00 UTC+8，工单池26张）', 13)
    ws.append([])
    ws.append(['数据口径', '工单关联订单均出自B2C订单池；当前状态为最近一次流转结果；最新事件为自上次更新以来发生的触发事件；evidence_ok=证据齐全性、review_dec=审核结论、ship_back=退货物流状态、qc=质检结论、refund_exec=退款执行结果', '', '', '', '', '', '', '', '', '', '', '', ''])
    ws.append([])
    hdr = ['工单号', '订单号', '渠道', '订单实付', '币种', '订单渠道状态', '售后类型', '当前状态',
           '提交时间', '最新事件', '证据齐全', '审核结论', '退货物流', '质检结论', '退款执行', '备注']
    ws.append(hdr); style_header(ws, ws.max_row, 16)
    for r in RESULTS:
        f = r['facts']
        ws.append([r['case_no'], r['order_no'], r['ch_full'], r['paid'], r['ccy'], r['cstatus'],
                   r['tp_full'], r['cur'], r['submit'], r['event'],
                   '是' if f['evidence_ok'] else '否', f['review_dec'] or '—',
                   f['ship_back'] or '—', f['qc'] or '—', f['refund_exec'] or '—', r['note']])
    autowidth(ws, [17, 20, 15, 10, 7, 11, 11, 14, 17, 16, 9, 10, 10, 10, 10, 30]); wrap_all(ws, 4)
    wb.save(os.path.join(ATT, '附件01_售后工单清单.xlsx'))

# ================= 附件02 状态流转规则 =================
def build_att02():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '流转规则'
    write_title(ws, '售后状态流转规则 AS-FLOW-2025-11版（按当前状态+最新事件+事实字段匹配，唯一命中）', 7)
    ws.append([]); ws.append(['规则编号', '当前状态', '触发事件', '附加条件', '流转至', '执行方', '', ''])
    style_header(ws, ws.max_row, 8)
    for row in RULES:
        ws.append(list(row) + ['', ''])
    ws.append([])
    ws.append(['终态定义', '已退款/已关闭-*/已拒绝(可申诉)/已驳回-证据不足 属终态或准终态，命中T-18不再流转（已驳回可由买家重新提交新工单）', '', '', '', '', '', ''])
    autowidth(ws, [10, 18, 14, 40, 26, 10, 4, 4]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件02_售后状态流转规则.xlsx'))

# ================= 附件03 订单与退款基线 =================
def build_att03():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单退款基线'
    write_title(ws, '关联订单与退款基线（工单引用订单的支付/退款事实，供交叉核验）', 7)
    ws.append([]); ws.append(['订单号', '渠道', '下单日期', '订单实付', '币种', '订单渠道支付状态', '网关退款流水合计', ''])
    style_header(ws, ws.max_row, 8)
    seen = set()
    for r in RESULTS:
        o = OMAP[r['order_no']]
        if r['order_no'] in seen: continue
        seen.add(r['order_no'])
        txns = [t for t in o['txns']]
        ref = sum(t['amount'] for t in txns if t['type'] == 'refund' and t['status'] == 'success')
        ws.append([r['order_no'], r['ch_full'], o['order_date'].isoformat(), o['paid'], o['ccy'],
                   o['channel_status'], round(ref, 2) if ref else 0, ''])
    autowidth(ws, [20, 15, 12, 10, 7, 14, 14, 4]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件03_订单与退款基线.xlsx'))

# ================= 附件04 更新口径 =================
def build_att04():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '更新口径'
    write_title(ws, '售后状态更新口径与SLA标准（AS-SPEC-2025-11版）', 3)
    ws.append([]); ws.append(['条款', '内容', ''])
    style_header(ws, ws.max_row, 3)
    for r in [
     ('U-01 快照时点', '全部时效计算以2025-11-05 18:00（UTC+8）为基准；工单时长=快照时点-提交时间。'),
     ('U-02 SLA标准', '仅退款48h、退货退款120h（含退货物流+质检）、换货72h；时长>SLA判逾期，>80%SLA判临期。'),
     ('U-03 更新优先级', '①终态工单（T-18）不更新；②匹配到流转规则的工单按规则更新状态；③未匹配规则的活跃工单按T-17巡检处理——逾期标记逾期，未逾期标记正常，状态不变。'),
     ('U-04 事件字典', '证据提交/审核完成/补充材料提交/补充超时/买家已发货/退货签收/质检完成/退款执行/换货发货/无新事件-例行巡检。'),
     ('U-05 状态字典', '活跃态：已提交/待审核/待补充材料/待寄回/退货运输中/待质检/退款处理中/换货处理中/换货已发货；终态：已退款/已关闭-*/已拒绝(可申诉7天)/已驳回-证据不足(可重提)。'),
     ('U-06 退款异常', '退款执行失败的工单流转至「退款异常-升级财务」，由财务组在24h内人工重试或转线下退款，不得自动重试。'),
     ('U-07 输出要求', '每单输出：更新后状态、命中规则编号、SLA标记（正常/临期/逾期）、工单时长h；汇总按更新后状态与SLA标记统计，分母=26。'),
    ]: ws.append(list(r))
    autowidth(ws, [14, 120, 4]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件04_售后状态更新口径与SLA.xlsx'))

# ================= Deliverable =================
def build_deliverable():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '状态更新总表'
    write_title(ws, '售后状态更新表（26工单，快照2025-11-05 18:00 UTC+8）', 13)
    ws.append([])
    hdr = ['工单号', '订单号', '渠道', '售后类型', '当前状态', '最新事件', '更新后状态',
           '命中规则', '工单时长h', 'SLA(h)', 'SLA标记', '备注']
    ws.append(hdr); style_header(ws, ws.max_row, 13)
    for r in RESULTS:
        ws.append([r['case_no'], r['order_no'], r['ch_full'], r['tp_full'], r['cur'], r['event'],
                   r['new'], r['rule'], r['hours'], r['sla'], r['sla_tag'] or r['sla_flag'], r['note']])
    ws.append([])
    ws.append(['合计', '', '', '', '', '', '', '', '', '', '', len(RESULTS)])
    autowidth(ws, [17, 20, 15, 10, 16, 16, 20, 9, 10, 9, 12, 30]); wrap_all(ws, 4)

    ws2 = wb.create_sheet('更新汇总')
    write_title(ws2, '更新结果与SLA汇总（分母=26工单）', 5)
    ws2.append([]); ws2.append(['维度', '类别', '单量', '占比(分母26)'])
    style_header(ws2, ws2.max_row, 4)
    from collections import Counter
    nc = Counter(r['new'] for r in RESULTS); fc = Counter(r['sla_flag'] for r in RESULTS)
    ws2.append(['更新后状态', '合计', len(RESULTS), '100.0%']); ws2.append([])
    for k, v in nc.most_common(): ws2.append(['更新后状态', k, v, f'{v}/26={v/26*100:.1f}%'])
    ws2.append([])
    for k, v in fc.most_common(): ws2.append(['SLA标记', k, v, f'{v}/26={v/26*100:.1f}%'])
    ws2.append([])
    rc = Counter(r['rule'] for r in RESULTS)
    for k in sorted(rc): ws2.append(['命中规则', k, rc[k], f'{rc[k]}/26={rc[k]/26*100:.1f}%'])
    autowidth(ws2, [12, 24, 8, 14]); wrap_all(ws2, 3)

    ws3 = wb.create_sheet('口径说明')
    write_title(ws3, '口径与边界说明', 2)
    ws3.append([])
    for t in [
     '①流转匹配：当前状态+最新事件+事实字段三元组唯一命中一条规则；未命中且非终态的活跃工单按T-17巡检处理。',
     '②终态工单（已退款/已关闭/已拒绝/已驳回）命中T-18不更新；已驳回工单可由买家重新提交。',
     '③SLA按售后类型：仅退款48h/退货退款120h/换货72h；逾期不阻断流转但须标记，退款失败工单升级财务24h内处理。',
     '④退款执行成功→已退款；失败→退款异常-升级财务（T-15），不得自动重试。',
     '⑤质检不合格→已关闭-质检不合格（退回买家），不进入退款流程。',
     '⑥全部时效以2025-11-05 18:00为基准，工单时长=快照-提交时间。',
    ]: ws3.append([t, ''])
    autowidth(ws3, [110, 4]); wrap_all(ws3, 3)
    wb.save(os.path.join(DEL, '售后状态更新表.xlsx'))

build_att01(); build_att02(); build_att03(); build_att04(); build_deliverable()

from collections import Counter
derived = dict(n=len(RESULTS),
               new=dict(Counter(r['new'] for r in RESULTS)),
               rules=dict(Counter(r['rule'] for r in RESULTS)),
               sla=dict(Counter(r['sla_flag'] for r in RESULTS)),
               results=[dict(case_no=r['case_no'], order_no=r['order_no'], ch=r['ch'], tp=r['tp'],
                             cur=r['cur'], new=r['new'], rule=r['rule'], event=r['event'],
                             hours=r['hours'], sla=r['sla'], sla_flag=r['sla_flag'],
                             sla_tag=r['sla_tag'], note=r['note']) for r in RESULTS])
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('cases:', len(RESULTS))
print('rules:', dict(sorted(Counter(r['rule'] for r in RESULTS).items())))
print('new:', dict(Counter(r['new'] for r in RESULTS)))
print('sla:', dict(Counter(r['sla_flag'] for r in RESULTS)))
