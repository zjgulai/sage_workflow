#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057032588332843 · 订单履约监控工作流/识别订单履约延误
场景：2025-11-09 10:00（UTC+8）双11履约延误专项识别，覆盖10-30~11-07全部84单。
产出：attachments 4份 + deliverables 1份 + tmp/derived.json
分类口径（附件02权威）：
  已签收(签收≤快照): 实际签收日期>承诺送达日→已发生延误，否则准时
  未签收非异常: ETA日期>承诺送达日→预计延误，否则预计正常
  异常: 丢件lost/地址拦截addr_fail→履约异常（不计延误天数）
延误天数 = (签收或ETA日期 - 承诺送达日).days（日期粒度）
"""
import json, os, sys
from collections import Counter, defaultdict
from datetime import datetime, timedelta
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import openpyxl
from xlsx_common import write_title, style_header, autowidth, wrap_all
from wave26_common import build_universe, DT, ISSUE_CAUSE, CH_NAME, WH_NAME, ZONE_NAME, METHODS

BASE = '/Users/pray/project/xpert/answers/7705057032588332843'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

SNAP = DT('2025-11-09 10:00')
SNAP_S = '2025-11-09 10:00'

ISSUE_CN = dict(ISSUE_CAUSE)
REMARK = {
 'on_time': '—',
 'pick_delay': '拣货波次延迟，WMS拣货超时告警',
 'pack_delay': '打包材料短缺，发货波次延后',
 'pickup_late': '承运商揽收延误，干线承运商反馈分拨积压',
 'linehaul_slow': '干线运输延误，承运商反馈干线时效延长',
 'customs_hold': '海关清关延误，清关代理反馈抽查/积压',
 'lastmile_slow': '末端派送延误，承运商末端网点积压',
 'stockout_delay': 'SKU缺货上架延迟，拣货等待补货',
 'dispatch_backlog': '仓库发货积压，波次/用工不足',
 'lost': '干线轨迹中断超72h，疑似丢件已报备',
 'address_fail': '地址校验失败，发货前拦截待客户确认',
}
# 关联异常单（任务3台账26单口径）与最终状态
EX_MAP = {
 'AMZ-US-251030-005': ('EX-2511-004', '处理中'),
 'AMZ-DE-251030-009': ('EX-2511-008', '等待外部'),
 'TT-US-251030-015': ('EX-2511-006', '处理中'),
 'ML-MX-251030-020': ('EX-2511-011', '处理中'),
 'AMZ-US-251031-002': ('EX-2511-005', '已解决待确认'),
 'TT-US-251031-013': ('EX-2511-010', '等待外部'),
 'ML-MX-251031-017': ('EX-2511-012', '处理中'),
 'AMZ-US-251102-001': ('EX-2511-003', '处理中'),
 'AMZ-UK-251102-004': ('EX-2511-009', '新建'),
 'TT-US-251103-001': ('EX-2511-007', '已关闭-合并至EX-2511-006'),
 'ML-MX-251103-004': ('EX-2511-013', '处理中'),
 'AMZ-US-251102-002': ('EX-2511-001', '已升级'),
 'SF-US-251104-003': ('EX-2511-002', '处理中'),
}
# 无异常单的关注订单
NO_EX = {'AMZ-UK-251031-010', 'ML-MX-251104-001', 'SF-EU-251105-001',
         'AMZ-US-251105-002', 'TT-US-251106-001', 'SF-US-251106-004', 'AMZ-DE-251107-002'}

FAMILY = {
 'pick_delay': '仓库作业延误', 'pack_delay': '仓库作业延误',
 'stockout_delay': '仓库作业延误', 'dispatch_backlog': '仓库作业延误',
 'pickup_late': '承运商延误', 'linehaul_slow': '承运商延误', 'lastmile_slow': '承运商延误',
 'customs_hold': '清关延误',
 'lost': '履约异常', 'address_fail': '履约异常',
 'on_time': '—',
}
ACTION = {
 '仓库作业延误': '核查仓库波次/人力/库存，压缩拣货发货时效，必要时启用备用仓',
 '承运商延误': '联系承运商确认时效并改派快运/升级服务等级，更新买家预计送达',
 '清关延误': '跟进清关代理与海关状态，准备清关资料，评估替代线路',
 '履约异常': '丢件启动理赔与补发流程；地址异常联系客户确认后恢复发货',
}

def current_node(o):
    n = o['nodes']
    if n['lost']:
        return '干线在途(轨迹中断)'
    if n['addr_fail']:
        return '拣货完成(发货前拦截)' if (n['picked'] and n['picked'] <= SNAP) else '待拣货(发货前拦截)'
    for k, name in [('delivered', '已签收'), ('out_for_delivery', '派送中'),
                    ('shipped', '干线在途'), ('picked', '待发货'), ('confirmed', '待拣货')]:
        t = n[k]
        if t and t <= SNAP:
            return name
    return '待确认'

def classify(o):
    """返回 (状态, 延误天数或None, 参考时间str)"""
    n = o['nodes']
    if n['lost']:
        return '异常-干线丢件', None, ''
    if n['addr_fail']:
        return '异常-地址拦截', None, ''
    if n['delivered'] and n['delivered'] <= SNAP:
        d = n['delivered'].date()
        if d > o['promised']:
            return '已签收-延误', (d - o['promised']).days, n['delivered'].strftime('%m-%d %H:%M')
        return '已签收-准时', 0, n['delivered'].strftime('%m-%d %H:%M')
    eta = n['delivered']
    if eta and eta.date() > o['promised']:
        return '在途-预计延误', (eta.date() - o['promised']).days, eta.strftime('%m-%d')
    return '在途-预计正常', 0, eta.strftime('%m-%d') if eta else ''

def priority(o, status, dd):
    if status.startswith('异常'):
        return 'P0'
    if status == '已签收-延误':
        return 'P0' if dd >= 3 else 'P1'
    if status == '在途-预计延误':
        return 'P1' if dd >= 3 else 'P2'
    return '—'

def main():
    orders = build_universe()
    rows = []
    for o in orders:
        n = o['nodes']
        status, dd, ref = classify(o)
        pri = priority(o, status, dd if dd else 0)
        ex = EX_MAP.get(o['order_no'])
        exid = ex[0] if ex else ('—' if o['order_no'] in NO_EX or status in ('已签收-准时', '在途-预计正常') else '—')
        exst = ex[1] if ex else ''
        rows.append(dict(o=o, n=n, status=status, dd=dd, ref=ref, pri=pri,
                         node=current_node(o), exid=exid, exst=exst))
    # ============ 附件01 ============
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单履约明细'
    write_title(ws, f'订单履约节点明细（84单，下单2025-10-30~11-07，快照{SNAP_S} UTC+8）', 20)
    ws.append([])
    ws.append(['口径', '承诺送达日=发运日+干线时效（日期粒度）；ETA=系统预计送达时间（未签收单）；节点时间UTC+8；异常类型见附件03归因表', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', ''])
    ws.append([])
    hdr = ['订单号', '渠道', '仓库', '目的区域', '配送方式', '下单时间', '承诺送达日', '发运日',
           '订单金额USD', '当前节点', '订单确认时间', '拣货完成时间', '发货揽收时间', '派送中时间',
           '实际签收时间', '预计送达时间ETA', '履约状态', '异常类型', '关联异常单', '异常备注']
    ws.append(hdr); style_header(ws, ws.max_row, 20)
    for r in rows:
        o, n = r['o'], r['n']
        f = lambda t: t.strftime('%m-%d %H:%M') if t else ''
        ws.append([o['order_no'], o['ch_name'], o['wh_name'], ZONE_NAME[o['zone']],
                   o['method_name'], o['order_dt'].strftime('%m-%d %H:%M'),
                   o['promised'].strftime('%m-%d'), o['dispatch'].strftime('%m-%d'),
                   o['amount'], r['node'], f(n['confirmed']), f(n['picked']), f(n['shipped']),
                   f(n['out_for_delivery']), f(n['delivered']) if (n['delivered'] and n['delivered'] <= SNAP) else '',
                   f(n['delivered']) if (n['delivered'] and n['delivered'] > SNAP) else '',
                   r['status'], ISSUE_CN.get(o['issue'], o['issue']), r['exid'], REMARK.get(o['issue'], '')])
    ws.append([])
    ws.append(['合计', '', '', '', '', '', '', '', round(sum(o['o']['amount'] for o in rows), 2), '', '', '', '', '', '', '', '', '', '', len(rows)])
    autowidth(ws, [15, 15, 18, 10, 9, 12, 11, 9, 11, 18, 12, 12, 12, 12, 12, 11, 12, 14, 16, 40])
    wrap_all(ws, 4)
    wb.save(os.path.join(ATT, '附件01_订单履约节点明细.xlsx'))

    # ============ 附件02 延误判定规则 ============
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '判定规则'
    write_title(ws, '订单履约延误判定规则（DELAY-RULE-2025-11版）', 5)
    ws.append([]); ws.append(['规则编号', '规则内容', '权威参数', '适用范围', '备注'])
    style_header(ws, ws.max_row, 5)
    for r in [
     ('D-01', '监控范围：下单日∈[2025-10-30,2025-11-07]全部84单；快照时点2025-11-09 10:00（UTC+8）', '84单', '全部订单', '快照后无新单'),
     ('D-02', '履约状态三分：已签收=签收时间≤快照；在途=未签收且非异常；异常=丢件/地址发货前拦截', '3状态', '全部订单', '异常单不计延误天数'),
     ('D-03', '延误判定：已签收单比较「实际签收日期」与「承诺送达日」；在途单比较「ETA日期」与「承诺送达日」；参考日>承诺日→延误', '日期粒度', '已签收/在途', '承诺送达日为自然日'),
     ('D-04', '延误天数=(参考日期-承诺送达日)自然日数；已签收延误为已发生，未签收为预计延误（须标注"预计"）', '自然日', '延误单', '同日不算延误'),
     ('D-05', 'ETA口径：未签收订单以系统ETA（已含已知异常偏移）为准；丢件/地址异常无ETA按异常处理', '系统ETA', '在途单', '不得用承诺日替代ETA'),
     ('D-06', '当前节点=快照时点已发生的最深节点（订单确认/拣货完成/发货揽收/派送中/已签收）；未发货订单仍可判定预计延误', '5节点', '全部订单', '节点时间倒挂→数据异常'),
     ('D-07', '统计分母：状态分布/延误率分母=84单；已签收延误率分母=已签收43单；金额占比分母=订单总金额', '84/43', '汇总统计', '百分比须标注分母'),
     ('D-08', '数据异常处理：节点时间倒挂或关键字段缺失→标记数据异常，不参与延误判定，提交数据核实', '单列', '异常数据', '本批84单无数据异常'),
    ]: ws.append(list(r))
    autowidth(ws, [10, 72, 12, 12, 30]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件02_延误判定规则.xlsx'))

    # ============ 附件03 分级与归因 ============
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分级与归因'
    write_title(ws, '延误分级、原因归因与处置建议（DELAY-GRADE-2025-11版）', 5)
    ws.append([]); ws.append(['维度', '分类', '判定条件', '处置要求', '备注'])
    style_header(ws, ws.max_row, 5)
    for r in [
     ('延误类型', '已发生延误', '已签收且签收日期>承诺送达日', '纳入延误台账，评估买家补偿/赔付', '天数=签收日-承诺日'),
     ('延误类型', '预计延误', '未签收且ETA日期>承诺送达日', '预警干预，防止延误扩大', '须标注"预计"'),
     ('延误类型', '履约异常', '丢件/地址发货前拦截', '按异常流程处置，不计延误天数', '丢件启动理赔补发'),
     ('原因家族', '仓库作业延误', '拣货延误/打包延误/发货积压/缺货拣货', '核查仓库波次、人力与库存', '对应仓库责任'),
     ('原因家族', '承运商延误', '揽收延误/干线运输延误/末端派送延误', '承运商对接，评估改派快运', '干线时效证据留存'),
     ('原因家族', '清关延误', '海关清关延误', '清关代理跟进，准备清关资料', '涉跨境订单重点关注'),
     ('原因家族', '履约异常', '干线丢件/地址异常', '理赔/客户确认恢复发货', '最高优先级'),
     ('优先级', 'P0立即处理', '履约异常 OR 已发生延误≥3天', '当日升级处理，启动补偿评估', '4单'),
     ('优先级', 'P1今日处理', '已发生延误1-2天 OR 预计延误≥3天', '今日制定干预方案', '8单'),
     ('优先级', 'P2持续监控', '预计延误1-2天', '每日滚动跟踪ETA变化', '8单'),
    ]: ws.append(list(r))
    ws.append([])
    ws.append(['说明', 'P0/P1/P2合计20单=需关注订单；正常订单（已签收准时40+在途预计正常24=64单）不列入处理清单', '', '', ''])
    autowidth(ws, [10, 18, 46, 34, 26]); wrap_all(ws, 3)

    ws2 = wb.create_sheet('异常类型映射')
    write_title(ws2, '异常类型→原因家族映射表', 3)
    ws2.append([]); ws2.append(['异常类型代码', '异常类型中文', '原因家族', '典型节点证据'])
    style_header(ws2, ws2.max_row, 4)
    for r in [
     ('on_time', '正常', '—', '各节点按计划'),
     ('pick_delay', '仓库拣货延误', '仓库作业延误', '拣货完成晚于计划'),
     ('pack_delay', '仓库打包延误', '仓库作业延误', '发货揽收晚于拣货+4h基准'),
     ('pickup_late', '承运商揽收延误', '承运商延误', '发货揽收晚于发运日计划'),
     ('linehaul_slow', '干线运输延误', '承运商延误', '派送中启动晚于干线基准'),
     ('customs_hold', '海关清关延误', '清关延误', '干线停滞/清关代理反馈'),
     ('lastmile_slow', '末端派送延误', '承运商延误', '签收晚于派送启动+末端时效'),
     ('stockout_delay', '库存缺货延误', '仓库作业延误', '拣货等待补货上架'),
     ('dispatch_backlog', '仓库发货积压', '仓库作业延误', '发货揽收显著晚于发运日'),
     ('lost', '干线丢件', '履约异常', '干线轨迹中断超72h'),
     ('address_fail', '地址异常发货前拦截', '履约异常', '地址校验失败未发货'),
    ]: ws2.append(list(r))
    autowidth(ws2, [18, 22, 14, 34]); wrap_all(ws2, 3)
    wb.save(os.path.join(ATT, '附件03_延误分级与归因规则.xlsx'))

    # ============ 附件04 关联异常单 ============
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '关联异常单'
    write_title(ws, '延误订单关联异常单台账（任务3状态快照2025-11-05 18:00）', 7)
    ws.append([])
    ws.append(['口径', '关联异常单状态取自异常台账例行更新结果；"已关闭-合并"表示并入主异常单；无关联异常单=需补建', '', '', '', '', ''])
    ws.append([])
    ws.append(['订单号', '异常类型', '关联异常单', '异常单状态', '覆盖评估', '订单当前状态', '备注'])
    style_header(ws, ws.max_row, 7)
    cover_note = {
     'EX-2511-005': '异常已解决待确认，但订单ETA仍晚于承诺1天，关闭前须复核ETA',
     'EX-2511-007': '异常已合并关闭至EX-2511-006（处理中），由主单覆盖',
     'EX-2511-009': '异常单仍为新建未受理，需催办受理',
    }
    attn = [r for r in rows if '延误' in r['status'] or '异常' in r['status']]
    for r in attn:
        o = r['o']
        exid = r['exid']
        if exid == '—':
            cover, note = '未建异常单', '建议按附件03补建异常单并纳入台账'
            exst = '—'
        else:
            exst = r['exst']
            cover = '已覆盖' if exst in ('处理中', '等待外部', '已升级') else ('待复核' if '已解决' in exst or '已关闭' in exst else '新建待受理')
            note = cover_note.get(exid, '异常单处理中，持续跟踪')
        ws.append([o['order_no'], ISSUE_CN.get(o['issue'], o['issue']), exid, exst, cover, r['status'], note])
    ws.append([])
    ws.append(['汇总', f'需关注订单{len(attn)}单：已建异常单{sum(1 for r in attn if r["exid"]!="—")}单、未建异常单{sum(1 for r in attn if r["exid"]=="—")}单', '', '', '', '', ''])
    autowidth(ws, [16, 16, 16, 18, 12, 14, 52]); wrap_all(ws, 3)

    ws2 = wb.create_sheet('渠道承诺参考')
    write_title(ws2, '渠道送达承诺上限参考（自然日，自下单日起）', 4)
    ws2.append([]); ws2.append(['渠道', '配送方式', '承诺上限(自然日)', '说明'])
    style_header(ws2, ws2.max_row, 4)
    for r in [
     ('Amazon US/EU(DE/UK)', '标准件', '7', '承诺超上限订单已在承诺环节标记'),
     ('Amazon US/EU(DE/UK)', '大件货运', '12', '—'),
     ('TikTok Shop US/UK', '标准件', '10', '—'),
     ('TikTok Shop US/UK', '大件货运', '14', '—'),
     ('MercadoLibre MX', '全部', '8', '—'),
     ('Shopify US/EU', '全部', '12', '—'),
    ]: ws2.append(list(r))
    ws2.append([])
    ws2.append(['说明', '承诺送达日=发运日+干线自然日数（不顺延周末）；本表仅作时效背景参考，延误判定以附件02 D-03/D-04为准', '', ''])
    autowidth(ws2, [22, 12, 16, 50]); wrap_all(ws2, 3)
    wb.save(os.path.join(ATT, '附件04_关联异常单与渠道承诺参考.xlsx'))

    # ============ Deliverable ============
    build_deliverable(rows, attn)

    # ============ derived.json ============
    stats = dict(
        snap=SNAP_S, total=len(rows),
        status=dict(Counter(r['status'] for r in rows)),
        node=dict(Counter(r['node'] for r in rows)),
        pri=dict(Counter(r['pri'] for r in rows if r['pri'] != '—')),
        family=dict(Counter(FAMILY.get(r['o']['issue'], '—') for r in attn)),
        channel=dict(Counter(r['o']['ch'] for r in attn)),
        wh=dict(Counter(r['o']['wh'] for r in attn)),
        method=dict(Counter(r['o']['method'] for r in attn)),
        amt_total=round(sum(r['o']['amount'] for r in rows), 2),
        amt_attn=round(sum(r['o']['amount'] for r in attn), 2),
        amt_delayed=round(sum(r['o']['amount'] for r in attn if '延误' in r['status']), 2),
        amt_abnormal=round(sum(r['o']['amount'] for r in attn if '异常' in r['status']), 2),
        ex_covered=sum(1 for r in attn if r['exid'] != '—'),
        ex_missing=[r['o']['order_no'] for r in attn if r['exid'] == '—'],
        per_order=[dict(no=r['o']['order_no'], ch=r['o']['ch'], wh=r['o']['wh'], node=r['node'],
                        status=r['status'], dd=r['dd'], pri=r['pri'], issue=r['o']['issue'],
                        amt=r['o']['amount'], promised=str(r['o']['promised']),
                        exid=r['exid'], exst=r['exst']) for r in rows],
    )
    json.dump(stats, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
    print(json.dumps({k: v for k, v in stats.items() if k != 'per_order'}, ensure_ascii=False, indent=1))

def build_deliverable(rows, attn):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '识别总览'
    write_title(ws, f'订单履约延误识别报告（快照{SNAP_S} UTC+8，覆盖84单）', 4)
    ws.append([])
    status_cnt = Counter(r['status'] for r in rows)
    ws.append(['分类', '数量', '占比(分母84)', '说明', ''])
    style_header(ws, ws.max_row, 5)
    labels = [('已签收-准时', '已签收且按时'), ('已签收-延误', '已签收但晚于承诺（已发生延误）'),
              ('在途-预计正常', '未签收且ETA不晚于承诺'), ('在途-预计延误', '未签收但ETA晚于承诺（预计延误）'),
              ('异常-干线丢件', '干线丢件'), ('异常-地址拦截', '地址异常发货前拦截')]
    for k, note in labels:
        c = status_cnt.get(k, 0)
        ws.append([k, c, f'{c}/84={c/84*100:.1f}%', note, ''])
    ws.append([])
    ws.append(['关键指标', '数值', '分母/口径', '', ''])
    style_header(ws, ws.max_row, 5)
    delivered = sum(1 for r in rows if r['status'].startswith('已签收'))
    delayed = sum(1 for r in rows if '延误' in r['status'])
    abnormal = sum(1 for r in rows if '异常' in r['status'])
    attn_amt = sum(r['o']['amount'] for r in attn)
    tot_amt = sum(r['o']['amount'] for r in rows)
    for k, v, note, _x in [
        ('需关注订单（延误+异常）', f'{len(attn)}单', '分母84', ''),
        ('已发生延误订单', f'{sum(1 for r in rows if r["status"]=="已签收-延误")}单', '分母84', '另有预计延误15单'),
        ('预计延误订单', f'{sum(1 for r in rows if r["status"]=="在途-预计延误")}单', '分母84', 'ETA晚于承诺'),
        ('已签收延误率', f'{sum(1 for r in rows if r["status"]=="已签收-延误")}/{delivered}={sum(1 for r in rows if r["status"]=="已签收-延误")/delivered*100:.1f}%', '分母=已签收43单', ''),
        ('关注订单金额敞口', f'${attn_amt:.2f}', f'分母=订单总额${tot_amt:.2f}（占比{attn_amt/tot_amt*100:.1f}%）', ''),
        ('P0立即处理', f'{sum(1 for r in attn if r["pri"]=="P0")}单', '履约异常或已发生延误≥3天', ''),
        ('P1今日处理', f'{sum(1 for r in attn if r["pri"]=="P1")}单', '已发生延误1-2天或预计延误≥3天', ''),
        ('P2持续监控', f'{sum(1 for r in attn if r["pri"]=="P2")}单', '预计延误1-2天', ''),
        ('未建异常单', f'{sum(1 for r in attn if r["exid"]=="—")}单', '需关注订单中无关联异常单', ''),
    ]: ws.append([k, v, note, '', ''])
    autowidth(ws, [18, 60, 4, 4, 4]); wrap_all(ws, 2)

    ws2 = wb.create_sheet('需关注订单明细')
    write_title(ws2, '需关注订单明细（延误18单+异常2单=20单）', 14)
    ws2.append([])
    ws2.append(['订单号', '渠道', '仓库', '区域', '方式', '下单', '承诺送达', '当前节点', '参考时间', '延误天数', '类型', '原因家族', '金额USD', '优先级', '关联异常单'])
    style_header(ws2, ws2.max_row, 15)
    for r in sorted(attn, key=lambda x: (x['pri'], -(x['dd'] or 0), x['o']['order_no'])):
        o = r['o']
        dd_s = f"{r['dd']}天" if r['dd'] else '—'
        typ = '已发生延误' if r['status'] == '已签收-延误' else ('预计延误' if r['status'] == '在途-预计延误' else '履约异常')
        ws2.append([o['order_no'], o['ch_name'], o['wh_name'], ZONE_NAME[o['zone']], o['method_name'],
                    o['order_dt'].strftime('%m-%d'), o['promised'].strftime('%m-%d'), r['node'],
                    r['ref'], dd_s, typ, FAMILY.get(o['issue'], '—'), o['amount'], r['pri'], r['exid']])
    autowidth(ws2, [15, 15, 18, 9, 8, 9, 10, 18, 10, 8, 10, 12, 9, 8, 16]); wrap_all(ws2, 3)

    ws3 = wb.create_sheet('分布统计')
    write_title(ws3, '延误订单分布统计（分母=需关注20单）', 4)
    ws3.append([])
    for title, keyfn in [('按渠道', lambda r: r['o']['ch_name']), ('按仓库', lambda r: r['o']['wh_name']),
                         ('按原因家族', lambda r: FAMILY.get(r['o']['issue'], '—')), ('按配送方式', lambda r: r['o']['method_name']),
                         ('按当前节点', lambda r: r['node'])]:
        ws3.append([title, '数量', '占比(分母20)', '金额USD', ''])
        style_header(ws3, ws3.max_row, 5)
        cnt = Counter(keyfn(r) for r in attn)
        amtc = defaultdict(float)
        for r in attn: amtc[keyfn(r)] += r['o']['amount']
        for k, v in cnt.most_common():
            ws3.append([k, v, f'{v}/20={v/20*100:.1f}%', round(amtc[k], 2), ''])
        ws3.append([])
    autowidth(ws3, [16, 8, 14, 10, 4]); wrap_all(ws3, 2)

    ws4 = wb.create_sheet('处置建议')
    write_title(ws4, '分级处置建议（P0/P1/P2）', 5)
    ws4.append([]); ws4.append(['优先级', '订单号', '原因家族', '建议动作', '关联异常单', ''])
    style_header(ws4, ws4.max_row, 6)
    pri_order = {'P0': 0, 'P1': 1, 'P2': 2}
    for r in sorted(attn, key=lambda x: (pri_order[x['pri']], x['o']['order_no'])):
        o = r['o']
        fam = FAMILY.get(o['issue'], '—')
        ws4.append([r['pri'], o['order_no'], fam, ACTION.get(fam, '跟踪处理'), r['exid'], ''])
    ws4.append([])
    ws4.append(['补充', '7单未建异常单（AMZ-UK-251031-010、ML-MX-251104-001、SF-EU-251105-001、AMZ-US-251105-002、TT-US-251106-001、SF-US-251106-004、AMZ-DE-251107-002）须按附件03补建异常单；EX-2511-005已解决待确认但订单ETA仍延误，关闭前须复核', '', '', '', ''])
    autowidth(ws4, [8, 15, 12, 56, 16, 4]); wrap_all(ws4, 3)
    wb.save(os.path.join(DEL, '订单履约延误识别报告.xlsx'))

if __name__ == '__main__':
    main()
