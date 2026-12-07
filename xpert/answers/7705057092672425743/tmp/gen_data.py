#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057092672425743 · 订单履约监控工作流/更新履约异常状态
场景：2025-11-05 18:00（UTC+8）履约异常例行状态更新。
对照事件流水与状态机规则更新26单异常台账，处理自动升级/自动关闭/无效事件。
产出：attachments 4份 + deliverables 1份 + tmp/derived.json
状态机在本脚本内实现，全部迁移结果由代码确定性计算。
"""
import json, os, sys
from collections import Counter
from datetime import datetime, timedelta
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
sys.path.insert(0, '/Users/pray/project/xpert/tmp/wave20')
import openpyxl
from xlsx_common import write_title, style_header, autowidth, wrap_all

BASE = '/Users/pray/project/xpert/answers/7705057092672425743'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

SNAP = datetime(2025, 11, 5, 18, 0)
DT = lambda s: datetime.fromisoformat(s)

STATES = ['OPEN', 'PROCESSING', 'WAITING_EXTERNAL', 'RESOLVED', 'CLOSED', 'ESCALATED']
STATE_CN = {'OPEN': '新建', 'PROCESSING': '处理中', 'WAITING_EXTERNAL': '等待外部',
            'RESOLVED': '已解决待确认', 'CLOSED': '已关闭', 'ESCALATED': '已升级'}
TERMINAL = {'CLOSED'}

# ============ 附件01 履约异常台账（初始状态） ============
# (编号, 关联订单, 类型, 渠道, 仓库, 发生时间, 初始状态, 责任人, 描述, SLA小时)
EX = [
 ('EX-2511-001','AMZ-US-251102-002','干线丢件','Amazon US','WH-US','2025-11-05 15:40','OPEN','王磊','UPS干线7天无轨迹更新疑似丢件','24'),
 ('EX-2511-002','SF-US-251104-003','地址异常','Shopify US','WH-US','2025-11-05 10:35','PROCESSING','陈静','地址校验规则升级触发发货前复核','24'),
 ('EX-2511-003','AMZ-US-251102-001','缺货拣货','Amazon US','WH-US','2025-11-05 08:15','OPEN','刘洋','NB-DB01上架延迟致拣货缺货','12'),
 ('EX-2511-004','AMZ-US-251030-005','仓库拣货延误','Amazon US','WH-US','2025-11-05 14:20','OPEN','刘洋','大件订单拣货延误未揽收（关联AL-01）','12'),
 ('EX-2511-005','AMZ-US-251031-002','打包发货延误','Amazon US','WH-US','2025-11-05 09:50','PROCESSING','赵敏','打包耗材短缺致发运延后（关联AL-03）','24'),
 ('EX-2511-006','TT-US-251030-015','承运商揽收延误','TikTok Shop US','WH-US','2025-11-04 18:30','PROCESSING','孙悦','UPS揽收延误致发运超时（关联AL-04）','24'),
 ('EX-2511-007','TT-US-251103-001','承运商揽收延误','TikTok Shop US','WH-US','2025-11-05 16:10','OPEN','孙悦','同线路揽收延误第二起','24'),
 ('EX-2511-008','AMZ-DE-251030-009','干线运输延误','Amazon DE','WH-EU','2025-11-05 11:20','PROCESSING','周琳','欧洲干线积压ETA延误约5天（关联AL-06）','24'),
 ('EX-2511-009','AMZ-UK-251102-004','干线运输延误','Amazon UK','WH-EU','2025-11-05 13:45','OPEN','周琳','英国干线ETA延误约4天','24'),
 ('EX-2511-010','TT-US-251031-013','干线运输延误','TikTok Shop US','WH-US','2025-11-05 10:05','PROCESSING','吴桐','美国中西部分拨积压（关联AL-07）','24'),
 ('EX-2511-011','ML-MX-251030-020','海关清关延误','MercadoLibre MX','WH-MX','2025-11-04 20:15','WAITING_EXTERNAL','郑凯','墨西哥城海关抽查清关延误（关联AL-08）','48'),
 ('EX-2511-012','ML-MX-251031-017','海关清关延误','MercadoLibre MX','WH-MX','2025-11-05 09:30','PROCESSING','郑凯','同线路清关延误第二起','24'),
 ('EX-2511-013','ML-MX-251103-004','仓库发货积压','MercadoLibre MX','WH-MX','2025-11-04 19:40','PROCESSING','郑凯','墨西哥仓用工不足发货积压（关联AL-05）','24'),
 ('EX-2511-014','—','OMS承诺引擎暂停','系统','平台','2025-11-01 18:30','RESOLVED','系统运维','双11前系统升级暂停承诺时效批处理','—'),
 ('EX-2511-015','—','WMS库存同步延迟','系统','WH-EU','2025-11-04 22:10','PROCESSING','IT-欧洲组','库存快照同步延迟约2小时','12'),
 ('EX-2511-016','—','TMS轨迹回传中断','系统','WH-US','2025-11-05 07:25','PROCESSING','IT-美国组','UPS轨迹回传中断影响在途监控','12'),
 ('EX-2511-017','TT-US全渠道','客服工单超时','客服','平台','2025-11-03 09:00','RESOLVED','客服组-李婷','双11咨询量激增工单超时','8'),
 ('EX-2511-018','SF-US','促销价签配置错误','运营','平台','2025-11-02 14:30','CLOSED','运营-王芳','黑五预售价配置错误已下架修正','—'),
 ('EX-2511-019','AMZ-DE','支付风控冻结批量订单','支付','平台','2025-11-04 16:50','PROCESSING','支付-赵倩','德国站风控规则误伤正常订单','12'),
 ('EX-2511-020','WH-MX','海外仓月度盘点差异','仓储','WH-MX','2025-11-01 10:20','WAITING_EXTERNAL','仓储-孙明','盘点差异待供应商书面确认','72'),
 ('EX-2511-021','WH-EU','DHL揽收预约系统故障','系统','WH-EU','2025-11-05 08:40','OPEN','IT-欧洲组','揽收预约接口超时（后核实为监控误报）','8'),
 ('EX-2511-022','AMZ-UK','店铺违规申诉驳回','合规','平台','2025-10-29 11:15','ESCALATED','合规-何静','产品认证文件申诉被平台驳回','—'),
 ('EX-2511-023','SF-EU','税务文件缺失','财务','平台','2025-11-03 15:30','PROCESSING','财务-吴悦','欧盟VAT文件缺失待补交','72'),
 ('EX-2511-024','内部','大促值班表未更新','内部','平台','2025-11-04 10:00','OPEN','HR-内勤','双11排班未同步至系统','24'),
 ('EX-2511-025','WH-US','退货逆向物流积压','仓储','WH-US','2025-11-02 09:30','WAITING_EXTERNAL','仓储-陈晨','退货件积压待承运商提货','72'),
 ('EX-2511-026','AMZ-US','买家差评集中投诉','客服','平台','2025-11-04 21:15','PROCESSING','客服-李婷','纸尿裤尺码投诉集中','24'),
]
EX_ID = {e[0]: e for e in EX}

# ============ 附件02 异常事件流水 ============
# (事件号, 异常号, 时间, 事件类型, 操作人, 说明[, 审批人])
EVENTS = [
 ('EV-001','EX-2511-001','2025-11-05 16:20','accept','王磊','受理干线丢件核查，已联系UPS理赔通道'),
 ('EV-002','EX-2511-001','2025-11-05 17:30','escalate_request','王磊','申请升级至承运商高级理赔组','履约经理-高翔'),
 ('EV-003','EX-2511-002','2025-11-05 11:00','wait_external','陈静','等待客户确认收货地址后恢复拣货'),
 ('EV-004','EX-2511-002','2025-11-05 15:30','external_reply','陈静','客户已确认地址，恢复拣货发货'),
 ('EV-005','EX-2511-004','2025-11-05 16:50','accept','刘洋','受理拣货延误工单，排入大件优先波次'),
 ('EV-006','EX-2511-005','2025-11-05 12:00','progress','赵敏','气泡膜到货部分恢复，发货波次延后约4小时'),
 ('EV-007','EX-2511-005','2025-11-05 16:30','resolve_confirm','赵敏','打包材料补齐订单已发货，申请解决确认'),
 ('EV-008','EX-2511-006','2025-11-05 10:00','progress','孙悦','已联系UPS预约次日揽收'),
 ('EV-009','EX-2511-007','2025-11-05 16:40','duplicate_merge','孙悦','与EX-2511-006同线路同原因，申请合并'),
 ('EV-010','EX-2511-008','2025-11-05 14:00','wait_external','周琳','等待DHL干线赔付时效方案回复'),
 ('EV-011','EX-2511-010','2025-11-05 15:20','wait_external','吴桐','等待UPS中西部分拨中心恢复时点'),
 ('EV-012','EX-2511-011','2025-11-05 09:00','external_reply','郑凯','海关已放行，转末端派送'),
 ('EV-013','EX-2511-011','2025-11-05 16:00','progress','郑凯','末端派送已预约，预计明日签收'),
 ('EV-014','EX-2511-012','2025-11-05 14:00','resolve_confirm','郑凯','清关完成订单已签收，申请解决确认'),
 ('EV-015','EX-2511-012','2025-11-05 16:30','customer_reopen','郑凯','买家反馈仍未收到货，申请重开处理'),
 ('EV-016','EX-2511-013','2025-11-05 11:00','progress','郑凯','加班波次已排产，积压订单优先发货'),
 ('EV-017','EX-2511-015','2025-11-05 08:30','progress','IT-欧洲组','同步延迟已修复，验证中'),
 ('EV-018','EX-2511-015','2025-11-05 15:00','resolve_confirm','IT-欧洲组','库存同步恢复正常，申请解决确认'),
 ('EV-019','EX-2511-017','2025-11-04 10:00','customer_confirm','客服-李婷','客户确认工单已解决，予以关闭'),
 ('EV-020','EX-2511-018','2025-11-05 09:00','progress','运营-王芳','尝试补充价签修正说明'),
 ('EV-021','EX-2511-019','2025-11-05 10:00','progress','支付-赵倩','误伤订单已批量解冻处理中'),
 ('EV-022','EX-2511-021','2025-11-05 12:00','false_positive','IT-欧洲组','接口超时系监控误报，预约功能实际正常'),
 ('EV-023','EX-2511-023','2025-11-05 14:00','progress','财务-吴悦','VAT文件已提交税务代理审核'),
 ('EV-024','EX-2511-024','2025-11-05 10:30','resolve_confirm','HR-内勤','尝试直接关闭值班表异常'),
 ('EV-025','EX-2511-026','2025-11-05 13:00','progress','客服-李婷','已联系供应商核实尺码标注问题'),
 ('EV-026','EX-9999','2025-11-05 11:00','progress','系统','测试事件（异常编号不存在）'),
 ('EV-027','EX-2511-006','2025-11-05 11:30','external_reply','孙悦','尝试登记外部回复'),
 ('EV-028','EX-2511-022','2025-11-04 15:00','escalation_handled','合规-何静','升级事项已提交平台二审材料'),
]

# ============ 状态机 ============
# 事件类型 -> {当前状态: 新状态}；None=保持原状态（仅刷新最近事件时间）
TRANSITIONS = {
 'accept':            {'OPEN': 'PROCESSING'},
 'progress':          {'OPEN': 'OPEN', 'PROCESSING': 'PROCESSING', 'WAITING_EXTERNAL': 'WAITING_EXTERNAL',
                       'RESOLVED': 'RESOLVED', 'ESCALATED': 'ESCALATED'},
 'wait_external':     {'PROCESSING': 'WAITING_EXTERNAL'},
 'external_reply':    {'WAITING_EXTERNAL': 'PROCESSING'},
 'resolve_confirm':   {'PROCESSING': 'RESOLVED', 'WAITING_EXTERNAL': 'RESOLVED', 'ESCALATED': 'RESOLVED'},
 'customer_confirm':  {'RESOLVED': 'CLOSED'},
 'customer_reopen':   {'RESOLVED': 'PROCESSING'},
 'false_positive':    {'OPEN': 'CLOSED', 'PROCESSING': 'CLOSED'},
 'duplicate_merge':   {'OPEN': 'CLOSED', 'PROCESSING': 'CLOSED', 'WAITING_EXTERNAL': 'CLOSED'},
 'escalate_request':  {'OPEN': 'ESCALATED', 'PROCESSING': 'ESCALATED', 'WAITING_EXTERNAL': 'ESCALATED', 'RESOLVED': 'ESCALATED'},
 'escalation_handled':{'ESCALATED': 'PROCESSING'},
 'note':              {'OPEN': 'OPEN', 'PROCESSING': 'PROCESSING', 'WAITING_EXTERNAL': 'WAITING_EXTERNAL',
                       'RESOLVED': 'RESOLVED', 'ESCALATED': 'ESCALATED'},
}
EVENT_CN = {'accept': '受理', 'progress': '进展反馈', 'wait_external': '转外部等待',
            'external_reply': '外部回复', 'resolve_confirm': '解决确认', 'customer_confirm': '客户确认',
            'customer_reopen': '客户反馈未解决', 'false_positive': '误报撤销', 'duplicate_merge': '重复合并',
            'escalate_request': '升级申请', 'escalation_handled': '升级处理完成', 'note': '备注'}
# 自动受理责任人（渠道值班表，附件04）
AUTO_OWNER = {'Amazon US': '王磊', 'Amazon DE': '周琳', 'Amazon UK': '周琳',
              'TikTok Shop US': '孙悦', 'TikTok Shop UK': '孙悦',
              'MercadoLibre MX': '郑凯', 'Shopify US': '陈静', 'Shopify EU': '陈静',
              '系统': '系统运维', '客服': '客服组-李婷', '运营': '运营-王芳', '支付': '支付-赵倩',
              '仓储': '仓储-值班', '财务': '财务-吴悦', '合规': '合规-何静', '内部': 'HR-内勤'}

def run_machine():
    """返回 {ex_id: {status, state_since, last_event, log:[...]}}"""
    st = {}
    for e in EX:
        st[e[0]] = dict(status=e[6], state_since=DT(e[5]), last_event=DT(e[5]),
                        opened=DT(e[5]), owner=e[7], log=[])
    results = []
    for ev in EVENTS:
        eid, exid, et, etype, op = ev[0], ev[1], DT(ev[2]), ev[3], ev[4]
        note = ev[5] if len(ev) > 5 else ''
        approver = ev[6] if len(ev) > 6 else ''
        rec = dict(eid=eid, exid=exid, time=et, etype=etype, op=op, note=note,
                   approver=approver, result='生效', new_status=None, reason='')
        if exid not in st:
            rec['result'] = '驳回'; rec['reason'] = '异常编号不存在'; results.append(rec); continue
        cur = st[exid]
        if cur['status'] in TERMINAL:
            rec['result'] = '驳回'; rec['reason'] = '异常已关闭（终态不可变更）'; results.append(rec); continue
        if etype not in TRANSITIONS or cur['status'] not in TRANSITIONS[etype]:
            rec['result'] = '驳回'
            rec['reason'] = f"{STATE_CN[cur['status']]}状态不允许{EVENT_CN.get(etype, etype)}"
            results.append(rec); continue
        newst = TRANSITIONS[etype][cur['status']]
        if newst != cur['status']:
            cur['state_since'] = et
        cur['status'] = newst
        cur['last_event'] = et
        rec['new_status'] = newst
        cur['log'].append((eid, et, etype, newst))
        results.append(rec)
    # 自动规则（按序执行，每条至多触发一次）
    auto = []
    for exid, cur in st.items():
        e = EX_ID[exid]
        ch = e[3]
        # AR1 OPEN满8h未受理→系统自动受理PROCESSING
        if cur['status'] == 'OPEN' and (SNAP - cur['state_since']) >= timedelta(hours=8):
            cur['status'] = 'PROCESSING'; cur['state_since'] = SNAP
            cur['owner'] = AUTO_OWNER.get(ch, '渠道值班')
            auto.append((exid, 'AR1', 'OPEN超8h未受理→系统自动受理转PROCESSING', cur['owner']))
        # AR2 PROCESSING自状态变更>24h无更新→ESCALATED
        elif cur['status'] == 'PROCESSING' and (SNAP - cur['state_since']) > timedelta(hours=24):
            cur['status'] = 'ESCALATED'; cur['state_since'] = SNAP
            auto.append((exid, 'AR2', 'PROCESSING超24h未更新→自动升级ESCALATED', cur['owner']))
        # AR3 WAITING_EXTERNAL进入>48h→ESCALATED
        elif cur['status'] == 'WAITING_EXTERNAL' and (SNAP - cur['state_since']) > timedelta(hours=48):
            cur['status'] = 'ESCALATED'; cur['state_since'] = SNAP
            auto.append((exid, 'AR3', 'WAITING_EXTERNAL超48h→自动升级ESCALATED', cur['owner']))
        # AR4 RESOLVED满72h→CLOSED
        elif cur['status'] == 'RESOLVED' and (SNAP - cur['state_since']) >= timedelta(hours=72):
            cur['status'] = 'CLOSED'; cur['state_since'] = SNAP
            auto.append((exid, 'AR4', 'RESOLVED满72h无关闭事件→自动关闭', cur['owner']))
    return st, results, auto

def build_att01():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '异常台账'
    write_title(ws, '履约异常台账（快照2025-11-05 18:00 UTC+8，更新前状态）', 11)
    ws.append([])
    ws.append(['口径', '状态枚举：OPEN新建/PROCESSING处理中/WAITING_EXTERNAL等待外部/RESOLVED已解决待确认/CLOSED已关闭/ESCALATED已升级；SLA=异常处理时限', '', '', '', '', '', '', '', '', ''])
    ws.append([])
    ws.append(['异常编号', '关联订单', '异常类型', '渠道', '仓库', '发生时间', '当前状态', '责任人', '异常描述', '处理SLA(h)', '最近状态变更时间'])
    style_header(ws, ws.max_row, 11)
    for e in EX:
        ws.append([e[0], e[1], e[2], e[3], e[4], e[5], STATE_CN[e[6]], e[7], e[8], e[9], e[5]])
    ws.append([])
    ws.append(['合计', '', '', '', '', '', '', '', '', '', len(EX)])
    autowidth(ws, [14, 20, 16, 18, 10, 18, 12, 14, 52, 11, 20]); wrap_all(ws, 4)
    wb.save(os.path.join(ATT, '附件01_履约异常台账.xlsx'))

def build_att02():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '事件流水'
    write_title(ws, '异常事件流水（2025-11-04~11-05，按时间排序）', 8)
    ws.append([])
    ws.append(['事件编号', '异常编号', '事件时间(UTC+8)', '事件类型', '操作人', '事件说明', '审批人', '备注'])
    style_header(ws, ws.max_row, 8)
    for ev in sorted(EVENTS, key=lambda x: x[2]):
        ws.append([ev[0], ev[1], ev[2], EVENT_CN.get(ev[3], ev[3]), ev[4], ev[5],
                   ev[6] if len(ev) > 6 else '', '升级申请须审批人签字' if ev[3] == 'escalate_request' else ''])
    ws.append([])
    ws.append(['口径', '事件按时间顺序处理；同一异常多事件按时间先后生效；无效迁移将被驳回并记录原因', '', '', '', '', '', ''])
    autowidth(ws, [10, 14, 20, 14, 16, 56, 14, 24]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件02_异常事件流水.xlsx'))

def build_att03():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '状态机规则'
    write_title(ws, '异常状态机与流转规则（EX-RULE-2025-11版）', 5)
    ws.append([]); ws.append(['规则编号', '规则内容', '权威参数', '适用范围', '备注'])
    style_header(ws, ws.max_row, 5)
    for r in [
     ('EX-01', '状态枚举：OPEN新建→PROCESSING处理中→WAITING_EXTERNAL等待外部→RESOLVED已解决待确认→CLOSED已关闭；ESCALATED已升级为并行状态',
      '6状态', '全部异常', 'CLOSED为终态'),
     ('EX-02', '受理：OPEN+accept→PROCESSING，责任人确认接单', 'OPEN→PROCESSING', '新建异常', '未受理不得直接解决'),
     ('EX-03', '外部等待：PROCESSING+wait_external→WAITING_EXTERNAL；WAITING_EXTERNAL+external_reply→PROCESSING',
      '双向流转', '需外部配合事项', '等待原因须注明外部方'),
     ('EX-04', '解决确认：PROCESSING/WAITING_EXTERNAL/ESCALATED+resolve_confirm→RESOLVED',
      '三源→RESOLVED', '处理完成事项', '须责任人确认'),
     ('EX-05', '客户确认：RESOLVED+customer_confirm→CLOSED；客户反馈未解决：RESOLVED+customer_reopen→PROCESSING',
      'RESOLVED双出口', '客户侧异常', '—'),
     ('EX-06', '误报撤销：OPEN/PROCESSING+false_positive→CLOSED；重复合并：OPEN/PROCESSING/WAITING_EXTERNAL+duplicate_merge→CLOSED（注明合并至主异常号）',
      '两类关闭', '误报/重复单', '合并须填主异常号'),
     ('EX-07', '升级：OPEN/PROCESSING/WAITING_EXTERNAL/RESOLVED+escalate_request→ESCALATED（须审批人）；ESCALATED+escalation_handled→PROCESSING',
      '升级双向', '重大/超时事项', '升级申请须审批人签字'),
     ('EX-08', '无效迁移一律驳回：CLOSED终态任何事件驳回；事件类型与当前状态不匹配驳回；异常编号不存在驳回；驳回须记录原因',
      '4类驳回', '全部事件', '驳回不改变状态'),
     ('EX-09', '自动受理AR1：OPEN满8h无受理事件→系统自动受理转PROCESSING，责任人按渠道值班表',
      '8h', 'OPEN异常', '见附件04值班表'),
     ('EX-10', '自动升级AR2：PROCESSING自最近状态变更>24h无更新→ESCALATED（超时未更新）',
      '24h', 'PROCESSING异常', '进展事件不重置状态变更时间'),
     ('EX-11', '自动升级AR3：WAITING_EXTERNAL自进入>48h→ESCALATED（外部等待超时）',
      '48h', 'WAITING_EXTERNAL异常', '—'),
     ('EX-12', '自动关闭AR4：RESOLVED满72h无关闭事件→自动CLOSED',
      '72h', 'RESOLVED异常', '—'),
     ('EX-13', '自动规则按AR1→AR2→AR3→AR4顺序执行，每条至多触发一次；ESCALATED不自动降级',
      '顺序执行', '快照时点', '快照=2025-11-05 18:00'),
    ]: ws.append(list(r))
    autowidth(ws, [10, 70, 18, 14, 30]); wrap_all(ws, 3)

    ws2 = wb.create_sheet('状态迁移表')
    write_title(ws2, '事件→状态迁移对照（EX-RULE附表）', 4)
    ws2.append([]); ws2.append(['事件类型', '允许源状态', '目标状态', '说明'])
    style_header(ws2, ws2.max_row, 4)
    for r in [
     ('accept 受理', 'OPEN', 'PROCESSING', '责任人确认接单'),
     ('progress 进展反馈', 'OPEN/PROCESSING/WAITING_EXTERNAL/RESOLVED/ESCALATED', '同状态', '仅刷新最近事件时间'),
     ('wait_external 转外部等待', 'PROCESSING', 'WAITING_EXTERNAL', '注明外部方'),
     ('external_reply 外部回复', 'WAITING_EXTERNAL', 'PROCESSING', '外部事项有回音'),
     ('resolve_confirm 解决确认', 'PROCESSING/WAITING_EXTERNAL/ESCALATED', 'RESOLVED', '处理完成待客户确认'),
     ('customer_confirm 客户确认', 'RESOLVED', 'CLOSED', '客户侧确认解决'),
     ('customer_reopen 客户反馈未解决', 'RESOLVED', 'PROCESSING', '重开处理'),
     ('false_positive 误报撤销', 'OPEN/PROCESSING', 'CLOSED', '确认误报'),
     ('duplicate_merge 重复合并', 'OPEN/PROCESSING/WAITING_EXTERNAL', 'CLOSED', '合并至主异常号'),
     ('escalate_request 升级申请', 'OPEN/PROCESSING/WAITING_EXTERNAL/RESOLVED', 'ESCALATED', '须审批人'),
     ('escalation_handled 升级处理完成', 'ESCALATED', 'PROCESSING', '回处理流程'),
    ]: ws2.append(list(r))
    autowidth(ws2, [22, 44, 14, 26]); wrap_all(ws2, 3)
    wb.save(os.path.join(ATT, '附件03_异常状态机与更新规则.xlsx'))

def build_att04():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '责任矩阵'
    write_title(ws, '异常责任矩阵与升级路径（OWN-2025-11版）', 5)
    ws.append([]); ws.append(['维度', '归属', '一线责任人', '自动受理责任人(AR1)', '升级路径'])
    style_header(ws, ws.max_row, 5)
    for r in [
     ('Amazon US', '美西仓履约', '王磊', '王磊', '王磊→渠道经理-高翔→履约总监'),
     ('Amazon DE', '欧洲仓履约', '周琳', '周琳', '周琳→欧洲区经理→履约总监'),
     ('Amazon UK', '欧洲仓履约', '周琳', '周琳', '周琳→欧洲区经理→履约总监'),
     ('TikTok Shop US', '美西仓履约', '孙悦', '孙悦', '孙悦→渠道经理-高翔→履约总监'),
     ('TikTok Shop UK', '欧洲仓履约', '孙悦', '孙悦', '孙悦→欧洲区经理→履约总监'),
     ('MercadoLibre MX', '墨西哥仓履约', '郑凯', '郑凯', '郑凯→拉美区经理→履约总监'),
     ('Shopify US', '美西仓履约', '陈静', '陈静', '陈静→独立站负责人→履约总监'),
     ('Shopify EU', '欧洲仓履约', '陈静', '陈静', '陈静→独立站负责人→履约总监'),
     ('系统/WMS/TMS', 'IT', 'IT-美国组/IT-欧洲组', '系统运维', 'IT组长→CTO'),
     ('客服', '客服中心', '客服组-李婷', '客服组-李婷', '李婷→客服总监'),
     ('仓储', '仓储中心', '仓储-值班', '仓储-值班', '仓储经理→供应链总监'),
     ('财务', '财务部', '财务-吴悦', '财务-吴悦', '吴悦→财务总监'),
     ('合规', '法务合规', '合规-何静', '合规-何静', '何静→法务总监'),
     ('内部/运营/支付', '职能', '对应职能值班', '对应值班', '职能负责人→部门总监'),
    ]: ws.append(list(r))
    ws.append([])
    ws.append(['说明', '自动受理(AR1)责任人=该渠道/条线值班责任人；升级申请须审批人签字（履约经理-高翔/欧洲区经理/拉美区经理/部门总监）', '', '', ''])
    autowidth(ws, [18, 12, 20, 20, 44]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件04_责任矩阵与升级路径.xlsx'))

# ============ Deliverable ============
def build_deliverable(st, results, auto):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '更新总览'
    write_title(ws, '履约异常状态更新表（2025-11-05 18:00 UTC+8例行更新）', 5)
    ws.append([])
    final = Counter(c['status'] for c in st.values())
    for k, v in [('更新对象', '履约异常台账26单'), ('事件处理', f'{len(results)}条（生效{sum(1 for r in results if r["result"]=="生效")}、驳回{sum(1 for r in results if r["result"]=="驳回")}）'),
                 ('自动规则触发', f'{len(auto)}条（AR1×{sum(1 for a in auto if a[1]=="AR1")}、AR2×{sum(1 for a in auto if a[1]=="AR2")}、AR3×{sum(1 for a in auto if a[1]=="AR3")}、AR4×{sum(1 for a in auto if a[1]=="AR4")}）')]:
        ws.append([k, v, '', '', ''])
    ws.append([]); ws.append(['更新后状态', '数量', '占比(分母26)', '', ''])
    style_header(ws, ws.max_row - 1, 5)
    for s in STATES:
        ws.append([STATE_CN[s], final.get(s, 0), f'{final.get(s,0)}/26={final.get(s,0)/26*100:.1f}%', '', ''])
    autowidth(ws, [14, 60, 4, 4, 4]); wrap_all(ws, 2)

    ws2 = wb.create_sheet('状态更新明细')
    write_title(ws2, '26单异常更新前后状态对照', 9)
    ws2.append([])
    ws2.append(['异常编号', '关联订单', '异常类型', '渠道', '更新前状态', '更新后状态', '变更依据', '责任人', '备注'])
    style_header(ws2, ws2.max_row, 9)
    # 变更依据：取最后生效事件或自动规则
    for e in EX:
        exid = e[0]; cur = st[exid]
        evs = [r for r in results if r['exid'] == exid and r['result'] == '生效']
        autos = [a for a in auto if a[0] == exid]
        basis = ''
        if autos:
            basis = autos[-1][2] + f'（{autos[-1][1]}）'
        elif evs:
            last = evs[-1]
            basis = f"{last['eid']} {EVENT_CN.get(last['etype'], last['etype'])}（{last['time'].strftime('%m-%d %H:%M')}）"
        else:
            basis = '无新事件，状态维持'
        note = ''
        if cur['status'] == 'ESCALATED':
            note = '已升级，等待上级处理'
        elif cur['status'] == 'OPEN':
            note = '未达自动受理时限，保持新建'
        ws2.append([exid, e[1], e[2], e[3], STATE_CN[e[6]], STATE_CN[cur['status']], basis, cur['owner'], note])
    autowidth(ws2, [14, 20, 16, 18, 12, 12, 50, 14, 30]); wrap_all(ws2, 3)

    ws3 = wb.create_sheet('事件处理记录')
    write_title(ws3, '事件流水处理结果（30条）', 8)
    ws3.append([])
    ws3.append(['事件编号', '异常编号', '事件时间', '事件类型', '操作人', '处理结果', '驳回原因/新状态', '审批人'])
    style_header(ws3, ws3.max_row, 8)
    for r in sorted(results, key=lambda x: x['time']):
        ws3.append([r['eid'], r['exid'], r['time'].strftime('%m-%d %H:%M'), EVENT_CN.get(r['etype'], r['etype']),
                    r['op'], r['result'], r['reason'] if r['result'] == '驳回' else STATE_CN.get(r['new_status'], ''), r['approver']])
    autowidth(ws3, [10, 14, 13, 14, 16, 10, 40, 14]); wrap_all(ws3, 3)

    ws4 = wb.create_sheet('自动规则执行')
    write_title(ws4, '自动规则触发记录（快照18:00执行）', 5)
    ws4.append([]); ws4.append(['异常编号', '规则', '触发条件', '执行结果', '责任人'])
    style_header(ws4, ws4.max_row, 5)
    for a in auto:
        ws4.append([a[0], a[1], a[2], '已执行', a[3]])
    ws4.append([])
    ws4.append(['未触发说明', 'EX-2511-009 OPEN未满8h保持新建；EX-2511-008/010等待外部未超48h；EX-2511-006/013处理未超24h；EX-2511-005/015解决未满72h；EX-2511-022升级后超24h由AR2再次升级', '', '', ''])
    autowidth(ws4, [14, 8, 50, 10, 14]); wrap_all(ws4, 3)
    wb.save(os.path.join(DEL, '履约异常状态更新表.xlsx'))

def main():
    st, results, auto = run_machine()
    build_att01(); build_att02(); build_att03(); build_att04()
    build_deliverable(st, results, auto)
    stats = dict(
        final={STATE_CN[k]: v for k, v in Counter(c['status'] for c in st.values()).items()},
        events_total=len(results), ok=sum(1 for r in results if r['result'] == '生效'),
        rejected=[(r['eid'], r['exid'], r['reason']) for r in results if r['result'] == '驳回'],
        auto=[(a[0], a[1], a[3]) for a in auto],
        per_ex={k: v['status'] for k, v in st.items()},
    )
    json.dump(stats, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
    print(json.dumps(stats, ensure_ascii=False, indent=1))

if __name__ == '__main__':
    main()
