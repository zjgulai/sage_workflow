#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056904453050112 · 订单履约监控工作流/监控订单履约节点
场景：2025-11-05 10:00（UTC+8）双11履约节点监控快照。
对在途订单执行节点进度核查：当前节点、节点滞留、计划时点判定。
产出：attachments 4份 + deliverables 1份 + tmp/derived.json
"""
import json, os, sys
from collections import Counter
from datetime import datetime, timedelta
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
sys.path.insert(0, '/Users/pray/project/xpert/tmp/wave20')
import openpyxl
from xlsx_common import write_title, style_header, autowidth, wrap_all
from wave26_common import (build_universe, CH_NAME, WH_NAME, ZONE_NAME, D)

BASE = '/Users/pray/project/xpert/answers/7705056904453050112'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

SNAP = datetime(2025, 11, 5, 10, 0)
NODE_SEQ = ['confirmed', 'picked', 'shipped', 'out_for_delivery', 'delivered']
NODE_NAME = {'confirmed': '订单确认', 'picked': '拣货完成', 'shipped': '发货揽收',
             'out_for_delivery': '派送中', 'delivered': '已签收'}

orders = build_universe()
# 在途订单 = 已下单且快照时未签收
def current_node(o):
    cur = 'confirmed'
    for k in NODE_SEQ:
        t = o['nodes'][k]
        if t and t <= SNAP:
            cur = k
    return cur

INFLIGHT = []
for o in orders:
    if o['order_dt'] >= SNAP:
        continue
    if o['nodes']['delivered'] and o['nodes']['delivered'] <= SNAP:
        continue
    INFLIGHT.append(o)
assert len(INFLIGHT) == 64, len(INFLIGHT)

# 数据异常注入：挑一单正常out_for_delivery订单，派送开始时间改到揽收前（倒挂）
ANOM_ORDER = None
for o in INFLIGHT:
    if current_node(o) == 'out_for_delivery' and o['issue'] == 'on_time':
        # 找滞留合理、状态正常的
        ANOM_ORDER = o
        break
assert ANOM_ORDER is not None
anom_outfd_orig = ANOM_ORDER['nodes']['out_for_delivery']
ANOM_ORDER['nodes']['out_for_delivery'] = ANOM_ORDER['nodes']['shipped'] - timedelta(hours=3)

def deadline(o, cur):
    if cur == 'confirmed':
        p = o['pick_plan']; return datetime(p.year, p.month, p.day, 20, 0), 'P1拣货时限'
    if cur == 'picked':
        d = o['dispatch']; return datetime(d.year, d.month, d.day, 20, 0), 'P2发货时限'
    if cur == 'shipped':
        p = o['promised']; return datetime(p.year, p.month, p.day, 20, 0), 'P3派送启动时限'
    if cur == 'out_for_delivery':
        p = o['promised']; return datetime(p.year, p.month, p.day, 23, 59), 'P4签收时限'
    return None, ''

def node_entry(o, cur):
    idx = NODE_SEQ.index(cur)
    if idx == 0:
        return o['nodes']['confirmed']
    return o['nodes'][NODE_SEQ[idx - 1]]

def has_inversion(o):
    ts = [o['nodes'][k] for k in NODE_SEQ]
    ts = [t for t in ts if t]
    return any(b < a for a, b in zip(ts, ts[1:]))

ROWS = []
for o in INFLIGHT:
    cur = current_node(o)
    dl, dlname = deadline(o, cur)
    gap = (dl - SNAP).total_seconds() / 3600
    if has_inversion(o):
        status = '数据异常'
    elif gap < 0:
        status = '超时'
    elif gap <= 24:
        status = '预警'
    else:
        status = '正常'
    entry = node_entry(o, cur)
    dwell = (SNAP - entry).total_seconds() / 3600 if entry else 0
    ROWS.append(dict(o=o, cur=cur, dl=dl, dlname=dlname, gap=gap, status=status,
                     entry=entry, dwell=dwell))

STAT = Counter(r['status'] for r in ROWS)
NODE_DIST = Counter(r['cur'] for r in ROWS)
CH_DIST = Counter(r['o']['ch'] for r in ROWS)
WH_DIST = Counter(r['o']['wh'] for r in ROWS)

# ============ 附件01 订单履约节点流水 ============
def build_att01():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '节点流水'
    write_title(ws, '在途订单履约节点流水（监控快照2025-11-05 10:00 UTC+8）', 13)
    ws.append([])
    ws.append(['口径', '时间统一UTC+8；节点时间为WMS/TMS回传时间，已发生节点为实际时间，未发生节点为系统计划/ETA时间；空白=节点未排期', '', '', '', '', '', '', '', '', '', '', ''])
    ws.append([])
    hdr = ['订单号', '渠道', '国家/站点', '目的区域', '履约仓', '商品明细',
           '承诺送达日', '计划发货日', '订单确认时间', '拣货完成时间',
           '发货揽收时间', '派送开始时间', '预计签收时间(ETA)']
    ws.append(hdr); style_header(ws, ws.max_row, 13)
    for o in INFLIGHT:
        n = o['nodes']
        def f(t): return t.strftime('%Y-%m-%d %H:%M') if t else ''
        ws.append([o['order_no'], o['ch_name'], o['country'], o['zone_name'], o['wh_name'],
                   o['item_str'], o['promised'].isoformat(), o['dispatch'].isoformat(),
                   f(n['confirmed']), f(n['picked']), f(n['shipped']),
                   f(n['out_for_delivery']), f(n['delivered'])])
    ws.append([])
    ws.append(['说明', f'共{len(INFLIGHT)}单在途（已下单未签收）；另有11单已于快照前签收、9单快照后新下单不在本表', '', '', '', '', '', '', '', '', '', '', ''])
    autowidth(ws, [20, 14, 10, 16, 18, 30, 11, 11, 17, 17, 17, 17, 17]); wrap_all(ws, 4)
    wb.save(os.path.join(ATT, '附件01_订单履约节点流水.xlsx'))

# ============ 附件02 节点监控规则与计划时点 ============
def build_att02():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '节点与计划时点'
    write_title(ws, '履约节点定义与计划时点规则（NODE-RULE-2025-11版）', 5)
    ws.append([]); ws.append(['规则编号', '规则内容', '权威参数', '适用范围', '备注'])
    style_header(ws, ws.max_row, 5)
    for r in [
     ('ND-01', '履约节点链：N1订单确认→N2拣货完成→N3发货揽收→N4派送中→N5已签收；当前节点=快照时刻前已发生的最深节点',
      '5节点', '全部在途订单', '节点时间倒挂或缺失→数据异常'),
     ('ND-02', 'P1拣货时限=发运日前第1个工作日20:00（发运日=T0+N工作日，工作日=周一至周五）',
      '发运日前1bd 20:00', '待拣货订单', '发运日见附件01计划发货日列'),
     ('ND-03', 'P2发货时限=计划发运日20:00；发运日=承运商上门揽收日',
      '发运日20:00', '待发货订单', '揽收后进入干线'),
     ('ND-04', 'P3派送启动时限=承诺送达日20:00；干线在途订单应已进入末端派送',
      '承诺日20:00', '干线在途订单', '承诺日见附件01承诺送达日列'),
     ('ND-05', 'P4签收时限=承诺送达日23:59；签收日晚于承诺日即构成履约延误',
      '承诺日23:59', '派送中订单', '与渠道时效考核联动'),
     ('ND-06', '状态判定：快照>计划时点→超时；计划时点-快照≤24h→预警；其余→正常；节点时间倒挂/缺失→数据异常（提交WMS核实，不参与超时/预警判定）',
      '24h预警窗', '全部在途订单', '预警含"今日到期"情形'),
     ('ND-07', '滞留时长=快照时刻-当前节点进入时刻（进入时刻=上一节点实际时间；待拣货节点=订单确认时间）',
      '小时', '全部在途订单', '仅供参考不作判定'),
    ]: ws.append(list(r))
    autowidth(ws, [10, 66, 22, 14, 34]); wrap_all(ws, 3)

    ws2 = wb.create_sheet('工作日历')
    write_title(ws2, '2025-10-30~11-10 工作日速查', 6)
    ws2.append([]); ws2.append(['日期', '星期', '是否工作日', '', '', ''])
    style_header(ws2, ws2.max_row, 6)
    import datetime as _dt
    wk = '一二三四五六日'
    for i in range(12):
        d = _dt.date(2025, 10, 30) + _dt.timedelta(days=i)
        ws2.append([d.isoformat(), '周' + wk[d.weekday()], '是' if d.weekday() < 5 else '否'])
    autowidth(ws2, [12, 8, 10, 4, 4, 4]); wrap_all(ws2, 3)
    wb.save(os.path.join(ATT, '附件02_节点监控规则与计划时点.xlsx'))

# ============ 附件03 WMS-TMS系统告警 ============
def build_att03():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '系统告警'
    write_title(ws, 'WMS/TMS系统告警与运营事件（2025-11-03~11-05）', 6)
    ws2_ = ws
    ws.append([]); ws.append(['告警编号', '系统', '告警/事件', '影响范围', '发生时段(UTC+8)', '状态'])
    style_header(ws, ws.max_row, 6)
    for r in [
     ('AL-01', 'WMS-美西仓', '美西仓B区拣货设备故障，拣货产能下降约40%', 'WH-US全部SKU', '2025-11-04 14:00~11-07 18:00', '处理中'),
     ('AL-02', 'WMS-美西仓', 'NB-DB01日用纸尿裤上架延迟，系统库存与实物不符', 'WH-US/NB-DB01', '2025-11-04 09:00~11-09 18:00', '处理中'),
     ('AL-03', 'WMS-美西仓', '打包耗材（气泡膜/纸箱）短缺，发货波次延后', 'WH-US全部SKU', '2025-11-04 16:00~11-05 12:00', '已恢复'),
     ('AL-04', 'TMS-UPS', 'UPS美西分拨中心人力紧张，揽收延误4~8小时', 'WH-US发UPS件', '2025-11-04 08:00~11-05 18:00', '处理中'),
     ('AL-05', 'WMS-墨西哥仓', '墨西哥仓双11临时用工不足，发货波次积压', 'WH-MX全部SKU', '2025-11-03 08:00~11-07 20:00', '处理中'),
     ('AL-06', 'TMS-DHL', '欧洲干线承运商分拨中心积压，干线时效普遍+2~3天', 'WH-EU发出干线', '2025-11-05 06:00~11-08 20:00', '处理中'),
     ('AL-07', 'TMS-UPS', 'UPS美国中西部分拨中心积压，US-C干线延误', 'WH-US→US-C', '2025-11-05 00:00~11-08 20:00', '处理中'),
     ('AL-08', '海关-MX', '墨西哥城海关系统升级+随机抽查加强', 'WH-MX→MX全部', '2025-11-04 00:00~11-08 23:59', '处理中'),
     ('AL-09', 'TMS-末端', '英国末端派送人力紧张预警（Royal Mail/DPD）', 'WH-EU→EU-UK末端', '2025-11-05 00:00~11-09 23:59', '预警'),
     ('AL-10', 'WMS-系统', '地址校验规则升级，部分订单触发发货前地址复核', '全仓', '2025-11-04 00:00起持续', '处理中'),
    ]: ws2_.append(list(r))
    autowidth(ws2_, [10, 12, 52, 22, 30, 10]); wrap_all(ws2_, 3)
    wb.save(os.path.join(ATT, '附件03_WMS-TMS系统告警.xlsx'))

# ============ 附件04 渠道发货时限与承诺口径 ============
def build_att04():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '渠道时限口径'
    write_title(ws, '渠道发货时限与送达承诺口径（CH-SLA-2025-11版）', 6)
    ws.append([]); ws.append(['渠道', '发货时限', '送达承诺上限', '时效考核', '口径说明', '备注'])
    style_header(ws, ws.max_row, 6)
    for r in [
     ('Amazon US', '下单后第2个工作日', '标准件7天/大件12天(自然日)', '迟延发货率(VTR)、订单缺陷率(ODR)', '发运日>ship-by日计迟延发货', 'FBA订单不在本监控范围'),
     ('Amazon DE', '下单后第2个工作日', '标准件7天/大件12天(自然日)', '同上', '同上', ''),
     ('Amazon UK', '下单后第2个工作日', '标准件7天/大件12天(自然日)', '同上', '同上', ''),
     ('TikTok Shop US', '下单后第3个工作日', '标准件10天/大件14天(自然日)', '延迟发货率、妥投时效', '同上', '达人直播订单优先级标记'),
     ('TikTok Shop UK', '下单后第3个工作日', '标准件10天/大件14天(自然日)', '同上', '同上', ''),
     ('MercadoLibre MX', '下单后第1个工作日', '8天(自然日)', 'Full履约要求、迟延发货', 'ML时限最严，周末单风险高', 'Full渠道次日达考核'),
     ('Shopify US', '下单后第5个工作日', '12天(自然日)', '自主承诺，无平台考核', '独立站客服兜底', ''),
     ('Shopify EU', '下单后第5个工作日', '12天(自然日)', '同上', '同上', ''),
    ]: ws.append(list(r))
    ws.append([])
    ws.append(['口径', 'ship-by日=下单日起第K个工作日（不含下单日）；送达上限=下单日+N自然日；工作日=周一至周五（附件02日历）', '', '', '', ''])
    autowidth(ws, [16, 18, 30, 30, 34, 26]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件04_渠道发货时限与承诺口径.xlsx'))

# ============ Deliverable ============
def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '监控总览'
    write_title(ws, '履约节点监控日报（快照2025-11-05 10:00 UTC+8）', 5)
    ws.append([])
    for k, v in [('监控范围', f'在途订单{len(INFLIGHT)}单（已下单未签收）'),
                 ('对照排除', '快照前已签收11单、快照后新下单9单'),
                 ('正常', str(STAT['正常'])), ('预警', str(STAT['预警'])),
                 ('超时', str(STAT['超时'])), ('数据异常', str(STAT['数据异常']))]:
        ws.append([k, v, '', '', ''])
    autowidth(ws, [14, 60, 4, 4, 4]); wrap_all(ws, 2)

    ws2 = wb.create_sheet('节点状态明细')
    write_title(ws2, '在途订单节点状态明细（64单）', 11)
    ws2.append([])
    ws2.append(['订单号', '渠道', '区域', '当前节点', '节点进入时间', '滞留时长h',
                '计划时点', '距时点h', '状态', '告警关联', '备注'])
    style_header(ws2, ws2.max_row, 11)
    ALERT_MAP = {
     'ML-MX-251030-020': 'AL-08', 'AMZ-US-251030-005': 'AL-01', 'AMZ-US-251102-001': 'AL-02',
     'TT-US-251103-001': 'AL-04', 'ML-MX-251103-004': 'AL-05', 'AMZ-DE-251030-009': 'AL-06',
     'ML-MX-251031-017': 'AL-08', 'AMZ-DE-251101-004': 'AL-01', 'ML-MX-251101-013': 'AL-08',
     'SF-US-251104-003': 'AL-10', 'AMZ-US-251105-002': 'AL-01',
    }
    for r in ROWS:
        o = r['o']
        note = ''
        if r['o']['order_no'] == ANOM_ORDER['order_no']:
            note = '派送开始时间早于发货揽收时间，时间戳倒挂'
        elif r['status'] == '超时':
            note = '已过计划时点，需立即干预'
        elif r['status'] == '预警' and r['o']['issue'] != 'on_time':
            note = '存在延误风险（干线/清关/末端）'
        ws2.append([o['order_no'], o['ch_name'], o['zone_name'], NODE_NAME[r['cur']],
                    r['entry'].strftime('%m-%d %H:%M') if r['entry'] else '',
                    round(r['dwell'], 1), r['dl'].strftime('%m-%d %H:%M') if r['dl'] else '',
                    round(r['gap'], 1), r['status'], ALERT_MAP.get(o['order_no'], ''), note])
    autowidth(ws2, [20, 14, 16, 10, 13, 10, 13, 10, 9, 10, 36]); wrap_all(ws2, 3)

    ws3 = wb.create_sheet('超时预警清单')
    write_title(ws3, '超时与预警订单清单（15单）', 8)
    ws3.append([])
    ws3.append(['订单号', '渠道', '当前节点', '超时/预警时长h', '疑似原因', '关联告警', '处置建议', ''])
    style_header(ws3, ws3.max_row, 8)
    CAUSE = {'customs_hold': '海关清关延误', 'pick_delay': '仓库拣货延误', 'stockout_delay': '库存缺货',
             'pickup_late': '承运商揽收延误', 'dispatch_backlog': '仓库发货积压',
             'linehaul_slow': '干线运输延误', 'on_time': '时效临界需关注', 'address_fail': '地址校验拦截'}
    for r in ROWS:
        if r['status'] in ('超时', '预警'):
            o = r['o']
            ws3.append([o['order_no'], o['ch_name'], NODE_NAME[r['cur']],
                        round(abs(r['gap']), 1), CAUSE.get(o['issue'], '待查'),
                        ALERT_MAP.get(o['order_no'], ''),
                        '立即升级：改派快运/拆单/联系承运商追件' if r['status'] == '超时' else '持续监控，准备干预预案', ''])
    autowidth(ws3, [20, 14, 10, 14, 18, 10, 40, 4]); wrap_all(ws3, 3)

    ws4 = wb.create_sheet('分仓分渠道统计')
    write_title(ws4, '节点状态分布（分母=在途64单）', 6)
    ws4.append([]); ws4.append(['维度', '类别', '正常', '预警', '超时', '数据异常'])
    style_header(ws4, ws4.max_row, 6)
    for dim, dist in [('履约仓', WH_DIST), ('渠道', CH_DIST)]:
        for k, v in sorted(dist.items()):
            sub = [r for r in ROWS if (r['o']['wh'] if dim == '履约仓' else r['o']['ch']) == k]
            ws4.append([dim, WH_NAME[k] if dim == '履约仓' else CH_NAME[k],
                        sum(1 for r in sub if r['status'] == '正常'),
                        sum(1 for r in sub if r['status'] == '预警'),
                        sum(1 for r in sub if r['status'] == '超时'),
                        sum(1 for r in sub if r['status'] == '数据异常')])
    autowidth(ws4, [10, 26, 8, 8, 8, 10]); wrap_all(ws4, 3)
    wb.save(os.path.join(DEL, '履约节点监控日报.xlsx'))

def main():
    build_att01(); build_att02(); build_att03(); build_att04()
    build_deliverable()
    stats = dict(
        inflight=len(INFLIGHT), delivered_by_snap=11, placed_after=9,
        status=dict(STAT), node_dist=dict(NODE_DIST), ch_dist=dict(CH_DIST),
        wh_dist=dict(WH_DIST),
        over=[(r['o']['order_no'], r['cur'], round(r['gap'], 1), r['o']['issue']) for r in ROWS if r['status'] == '超时'],
        warn=[r['o']['order_no'] for r in ROWS if r['status'] == '预警'],
        anom=ANOM_ORDER['order_no'],
    )
    json.dump(stats, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
    print(json.dumps(stats, ensure_ascii=False, indent=1, default=str))

if __name__ == '__main__':
    main()
