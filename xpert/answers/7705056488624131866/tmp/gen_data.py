#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056488624131866 · 即时配送调度监控工作流/监控即时订单分配
场景：棉朵BloomBaby「棉朵闪送」同城即配，2025-11-08（双11首日·周六）19:30晚高峰快照。
监控9个分区（杭州/上海/成都×3区）的即时订单分配状态：订单池、骑手在手负载、
未分配/超时未分配/紧急单识别、运力缺口与风险分级、分区调度处置建议。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有数字由本脚本确定性生成，可由附件复算。
"""
import json, os, sys
from datetime import datetime, timedelta
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
sys.path.insert(0, '/Users/pray/project/xpert/tmp/wave20')
import openpyxl
from xlsx_common import write_title, style_header, autowidth, wrap_all

BASE = '/Users/pray/project/xpert/answers/7705056488624131866'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

SNAP = datetime(2025, 11, 8, 19, 30)          # 监控快照时刻（T6时段18:00-20:00进行中）
PROMISE_H = 3                                 # 承诺时效：下单+3小时送达
UNASSIGN_ALERT_MIN = 30                       # 未分配超30分钟→异常（AL-05）
SLA_URGENT_MIN = 45                           # 距承诺送达<45分钟且未分配→紧急（AL-06）
RIDER_SLOT_CAP = 4                            # 同时在途上限4单（监控口径：在手未送达单）
LOAD_HIGH, LOAD_WATCH = 4.5, 3.5              # 人均负载阈值（AL-04）

# ============ 分区定义（附件05） ============
# (分区编码, 城市, 分区名, 相邻分区)
ZONES = [
 ('HZ-XH', '杭州', '西湖区',  ['HZ-GS']),
 ('HZ-GS', '杭州', '拱墅区',  ['HZ-XH', 'HZ-BJ']),
 ('HZ-BJ', '杭州', '滨江区',  ['HZ-GS']),
 ('SH-PD', '上海', '浦东新区', ['SH-XH']),
 ('SH-XH', '上海', '徐汇区',  ['SH-PD', 'SH-JA']),
 ('SH-JA', '上海', '静安区',  ['SH-XH']),
 ('CD-JJ', '成都', '锦江区',  ['CD-WH']),
 ('CD-WH', '成都', '武侯区',  ['CD-JJ', 'CD-GX']),
 ('CD-GX', '成都', '高新区',  ['CD-WH']),
]
ZONE = {z[0]: z for z in ZONES}
CITY_ZONES = {}
for z in ZONES: CITY_ZONES.setdefault(z[1], []).append(z[0])

# ============ 附件03 数据源：骑手台账 ============
# zone -> [(骑手编号, 在手单数)]; 在手=已分配未送达单；上限4单
RIDERS = {
 'HZ-XH': [('HZ-XH-R1', 4), ('HZ-XH-R2', 4), ('HZ-XH-R3', 3)],
 'HZ-GS': [('HZ-GS-R1', 3), ('HZ-GS-R2', 3), ('HZ-GS-R3', 3)],
 'HZ-BJ': [('HZ-BJ-R1', 4), ('HZ-BJ-R2', 3)],
 'SH-PD': [('SH-PD-R1', 4), ('SH-PD-R2', 4), ('SH-PD-R3', 3), ('SH-PD-R4', 2)],
 'SH-XH': [('SH-XH-R1', 4), ('SH-XH-R2', 4), ('SH-XH-R3', 4)],
 'SH-JA': [('SH-JA-R1', 4), ('SH-JA-R2', 4), ('SH-JA-R3', 3)],
 'CD-JJ': [('CD-JJ-R1', 4), ('CD-JJ-R2', 3)],
 'CD-WH': [('CD-WH-R1', 4), ('CD-WH-R2', 3)],
 'CD-GX': [('CD-GX-R1', 3), ('CD-GX-R2', 2)],
}
# 骑手在手单数合计必须=该区已分配订单数（下方校验）

# ============ 附件02 数据源：订单池 ============
# zone -> (active总数, unassigned下单时间列表['HH:MM',...])
# 未分配单下单时间决定其异常类别：<17:15→紧急(SLA<45min)；<19:00→超时未分配；否则正常待分配
ZONE_PLAN = {
 'HZ-XH': (13, ['16:55', '19:10']),
 'HZ-GS': (10, ['19:15']),
 'HZ-BJ': (10, ['17:05', '18:40', '19:20']),
 'SH-PD': (17, ['17:10', '18:30', '18:55', '19:22']),
 'SH-XH': (15, ['16:50', '18:45', '19:18']),
 'SH-JA': (13, ['18:50', '19:25']),
 'CD-JJ': ( 9, ['17:00', '19:05']),
 'CD-WH': ( 8, ['18:35']),
 'CD-GX': ( 6, ['19:12']),
}

def parse_t(s):
    h, m = s.split(':'); return SNAP.replace(hour=int(h), minute=int(m), second=0)

def classify_unassigned(order_time):
    """返回 (异常类别, 处置优先级)"""
    age = (SNAP - order_time).total_seconds() / 60
    sla_left = (order_time + timedelta(hours=PROMISE_H) - SNAP).total_seconds() / 60
    if sla_left < SLA_URGENT_MIN:
        return '紧急-未分配SLA<45min', 'P0'
    if age > UNASSIGN_ALERT_MIN:
        return '超时未分配>30min', 'P1'
    return '待分配-正常', 'P2'

ORDERS = []   # dict per order
seq = 0
def add_order(zone, city, zname, otime, status, rider=None, rider_load=None):
    global seq
    seq += 1
    promise = otime + timedelta(hours=PROMISE_H)
    sla_left = (promise - SNAP).total_seconds() / 60
    rec = dict(no=f'IB{seq:04d}', city=city, zone=zname, zone_code=zone,
               otime=otime.strftime('%H:%M'), promise=promise.strftime('%H:%M'),
               sla_left=round(sla_left), status=status, rider=rider or '',
               rider_load=rider_load if rider_load is not None else '',
               flag='', prio='')
    if status == '未分配':
        rec['flag'], rec['prio'] = classify_unassigned(otime)
    ORDERS.append(rec)

for zcode, city, zname, _ in ZONES:
    active, una_times = ZONE_PLAN[zcode]
    n_assigned = active - len(una_times)
    # 校验骑手在手合计=已分配数
    assert sum(l for _, l in RIDERS[zcode]) == n_assigned, (zcode, n_assigned)
    # 已分配订单：按骑手负载逐个生成，骑手编号 round-robin by load
    slots = []
    for rid, load in RIDERS[zcode]:
        slots += [rid] * load
    assert len(slots) == n_assigned
    base = datetime(2025, 11, 8, 17, 40)
    for i, rid in enumerate(slots):
        ot = base + timedelta(minutes=i * 7)          # 17:40 起每单+7min，最晚约19:1x
        if ot > SNAP: ot = SNAP - timedelta(minutes=5)
        load_now = RIDERS[zcode][[r[0] for r in RIDERS[zcode]].index(rid)][1]
        add_order(zcode, city, zname, ot, '配送中', rid, load_now)
    for ts in una_times:
        add_order(zcode, city, zname, parse_t(ts), '未分配')

assert len(ORDERS) == sum(v[0] for v in ZONE_PLAN.values())

# ============ 分区指标计算（AL-04~07） ============
def zone_metrics(zcode):
    city, zname = ZONE[zcode][1], ZONE[zcode][2]
    zorders = [o for o in ORDERS if o['zone_code'] == zcode]
    zriders = RIDERS[zcode]
    active = len(zorders)
    unassigned = [o for o in zorders if o['status'] == '未分配']
    assigned = active - len(unassigned)
    riders = len(zriders)
    load = round(active / riders, 2)
    cap = riders * RIDER_SLOT_CAP
    gap_orders = max(0, active - cap)               # 运力缺口（单）
    need_riders = -(-gap_orders // RIDER_SLOT_CAP) if gap_orders else 0  # ceil
    urgent = sum(1 for o in unassigned if o['flag'].startswith('紧急'))
    overtime = sum(1 for o in unassigned if o['flag'].startswith('超时'))
    spare_slots = max(0, cap - active)              # 富余运力（单）
    # 风险等级（AL-04/05/06组合）
    if urgent >= 1 or len(unassigned) >= 4 or load >= LOAD_HIGH:
        risk = '高'
    elif len(unassigned) >= 2 or overtime >= 1 or load >= LOAD_WATCH:
        risk = '关注'
    else:
        risk = '正常'
    return dict(zone=zcode, city=city, zname=zname, active=active, assigned=assigned,
                unassigned=len(unassigned), urgent=urgent, overtime=overtime,
                riders=riders, load=load, cap=cap, gap_orders=gap_orders,
                need_riders=need_riders, spare=spare_slots, risk=risk,
                neighbors=[ZONE[n][2] for n in ZONE[zcode][3]])

ZM = {z[0]: zone_metrics(z[0]) for z in ZONES}
for z in ZONES:
    m = ZM[z[0]]
    print(z[0], z[2], 'active', m['active'], 'una', m['unassigned'], 'riders', m['riders'],
          'load', m['load'], 'gap', m['gap_orders'], 'risk', m['risk'],
          'urgent', m['urgent'], 'ot', m['overtime'])

tot = dict(active=sum(m['active'] for m in ZM.values()),
           unassigned=sum(m['unassigned'] for m in ZM.values()),
           urgent=sum(m['urgent'] for m in ZM.values()),
           overtime=sum(m['overtime'] for m in ZM.values()),
           riders=sum(m['riders'] for m in ZM.values()),
           gap=sum(m['gap_orders'] for m in ZM.values()),
           need_riders=sum(m['need_riders'] for m in ZM.values()))
print('TOTAL', tot, 'risk dist:', {r: sum(1 for m in ZM.values() if m['risk']==r) for r in ['高','关注','正常']})

# ============ 附件01 即配履约与分配规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '履约规则'
write_title(ws, '棉朵BloomBaby · 「棉朵闪送」即配履约规则（与任务预测口径一致）', 4)
ws.append([]); ws.append(['规则编号','规则内容','适用范围','权威参数'])
style_header(ws, ws.max_row, 4)
for r in [
 ['IF-01','服务城市与前置仓','杭州/上海/成都三城前置仓覆盖城区','杭州文三路/上海静安/成都高新'],
 ['IF-02','履约时段','每日08:00-22:00共7个2小时履约时段','T1 08-10/T2 10-12/T3 12-14/T4 14-16/T5 16-18/T6 18-20/T7 20-22'],
 ['IF-03','承诺时效','下单后3小时内送达（同区）；跨区4小时达','超时单计入SLA违约'],
 ['IF-04','骑手产能','单骑手每2小时履约时段可完成8单；同时在途上限4单','监控口径：在手未送达单≤4'],
 ['IF-05','SKU白名单','仅高频耗材/喂养小件可即配','白名单14个SKU'],
 ['IF-06','截单时间','前一日22:00前置仓截单','双11期间不变'],
]:
    ws.append(r)
ws2 = wb.create_sheet('分配规则AL')
write_title(ws2, '即时订单分配规则（AL-01~08）', 4)
ws2.append([]); ws2.append(['规则编号','规则名称','规则内容','权威参数/阈值'])
style_header(ws2, ws2.max_row, 4)
for r in [
 ['AL-01','分配优先级','未分配订单按①承诺送达时间升序②配送距离最近③骑手负载最低排序匹配骑手','三键排序，承诺时间第一优先'],
 ['AL-02','骑手负载上限','单骑手同时在途（在手未送达）订单≤4单；达到上限不可再接单','在途上限=4单（附件01 IF-04）'],
 ['AL-03','区内优先与溢出','订单优先分配本区骑手；本区可接单骑手=0时溢出至相邻区（邻接关系见附件05）','相邻区清单以附件05为准'],
 ['AL-04','人均负载分级','分区人均负载=订单池活跃单数÷在岗骑手数；≥4.5为高、≥3.5为关注、<3.5为正常','分母=在岗骑手数（附件03）'],
 ['AL-05','未分配超时','订单支付后未分配超过30分钟→登记异常，优先级P1','阈值=30分钟'],
 ['AL-06','紧急单识别','未分配订单距承诺送达时间<45分钟→紧急单，优先级P0，须人工指派','阈值=45分钟；承诺=下单+3小时'],
 ['AL-07','运力缺口测算','分区运力缺口=Max(0, 订单池−在岗骑手数×4)；需增援骑手=⌈缺口÷4⌉','缺口按单计、增援按骑手计'],
 ['AL-08','风险分级与升级','高风险区→立即启动溢出调度+平台众包召集，30分钟未消化升级调度主管；关注区→备勤待命；正常区→常规监控','高=紧急单≥1或未分配≥4或人均≥4.5；关注=未分配≥2或超时≥1或人均≥3.5'],
]:
    ws2.append(r)
autowidth(ws, [10, 60, 22, 40]); wrap_all(ws, 4)
autowidth(ws2, [10, 20, 80, 46]); wrap_all(ws2, 4)
wb.save(os.path.join(ATT, '附件01_即配履约与分配规则.xlsx'))

# ============ 附件02 即时订单池明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单池明细'
write_title(ws, '棉朵BloomBaby · 附件02 即时订单池明细（快照2025-11-08 19:30，T6时段进行中）', 11)
ws.append([]); ws.append(['订单号','城市','分区','下单时间','承诺送达时间','距承诺剩余(分钟)',
                          '状态','骑手编号','骑手在手单数','异常标记','处置优先级'])
style_header(ws, ws.max_row, 11)
for o in ORDERS:
    ws.append([o['no'], o['city'], o['zone'], o['otime'], o['promise'], o['sla_left'],
               o['status'], o['rider'], o['rider_load'], o['flag'], o['prio']])
autowidth(ws, [10, 8, 12, 10, 12, 14, 10, 12, 12, 22, 10])
ws2 = wb.create_sheet('口径说明')
write_title(ws2, '口径说明', 2)
ws2.append(['项目','说明'])
style_header(ws2, 2, 2)
for r in [
 ['快照口径','截至2025-11-08 19:30已支付但未送达的即时订单；含T5时段尾单与T6时段新单；已完成订单不在池内'],
 ['承诺送达','=下单时间+3小时（附件01 IF-03同区口径）；跨区4小时单按4小时计'],
 ['状态定义','配送中=已分配骑手正在配送；未分配=支付后尚未完成骑手匹配（含匹配中）'],
 ['骑手在手单数','该骑手截至快照的在手未送达订单数；=4为在途上限触顶不可再接单'],
 ['异常标记','紧急-未分配SLA<45min（AL-06/P0）；超时未分配>30min（AL-05/P1）；待分配-正常（P2）'],
 ['数据局限','订单池为单时刻快照；配送中的订单随时完结，监控指标需滚动刷新'],
]:
    ws2.append(r)
autowidth(ws2, [16, 100]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, '附件02_即时订单池明细.xlsx'))

# ============ 附件03 骑手台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '骑手台账'
write_title(ws, '棉朵BloomBaby · 附件03 骑手台账与在岗状态（快照2025-11-08 19:30）', 8)
ws.append([]); ws.append(['骑手编号','城市','分区','状态','在手单数','在途上限','是否可接单','备注'])
style_header(ws, ws.max_row, 8)
for zcode, city, zname, _ in ZONES:
    for rid, load in RIDERS[zcode]:
        can = '否-触顶' if load >= RIDER_SLOT_CAP else ('是-剩余%d单' % (RIDER_SLOT_CAP - load))
        note = '在途上限触顶' if load >= RIDER_SLOT_CAP else ('接近上限' if load == RIDER_SLOT_CAP - 1 else '正常')
        ws.append([rid, city, zname, '在岗', load, RIDER_SLOT_CAP, can, note])
autowidth(ws, [14, 8, 12, 8, 10, 10, 14, 16])
ws2 = wb.create_sheet('分区运力汇总')
write_title(ws2, '分区运力汇总（骑手×在途上限=运力上限）', 7)
ws2.append([]); ws2.append(['分区','城市','在岗骑手数','人均负载阈值参考','运力上限(单)','可接单骑手数','触顶骑手数'])
style_header(ws2, ws2.max_row, 7)
for zcode, city, zname, _ in ZONES:
    zr = RIDERS[zcode]
    cap = len(zr) * RIDER_SLOT_CAP
    can_take = sum(1 for _, l in zr if l < RIDER_SLOT_CAP)
    full = sum(1 for _, l in zr if l >= RIDER_SLOT_CAP)
    ws2.append([zname, city, len(zr), '≥4.5高/≥3.5关注', cap, can_take, full])
autowidth(ws2, [12, 8, 12, 20, 14, 12, 12])
ws3 = wb.create_sheet('口径说明')
write_title(ws3, '口径说明', 2)
ws3.append(['项目','说明'])
style_header(ws3, 2, 2)
for r in [
 ['在手单数','截至快照该骑手已分配未送达的订单数；监控口径上限=4单（附件01 IF-04/AL-02）'],
 ['可接单','在手<4单的骑手可继续接单；=4触顶不可接单；>4为超载异常（本快照无超载）'],
 ['运力上限','分区运力上限=在岗骑手数×4单（在途口径）；订单池活跃单数超出即产生运力缺口（AL-07）'],
 ['数据局限','骑手状态为快照时刻值；骑手完结订单后负载实时下降，需滚动刷新'],
]:
    ws3.append(r)
autowidth(ws3, [16, 100]); wrap_all(ws3, 3)
wb.save(os.path.join(ATT, '附件03_骑手台账与在岗状态.xlsx'))

# ============ 附件04 上一时段分配执行摘要 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'T5执行摘要'
write_title(ws, '棉朵BloomBaby · 附件04 上一履约时段（T5 16:00-18:00）分配执行摘要', 8)
ws.append([]); ws.append(['分区','城市','T5订单量(单)','按时送达(单)','按时送达率','平均配送时长(分钟)',
                          '未分配峰值(单)','备注'])
style_header(ws, ws.max_row, 8)
# 确定性常量：按分区规模生成T5摘要
T5 = {
 'HZ-XH': (22, 21, 38, 3), 'HZ-GS': (19, 18, 40, 2), 'HZ-BJ': (18, 16, 44, 4),
 'SH-PD': (28, 25, 42, 5), 'SH-XH': (24, 21, 46, 6), 'SH-JA': (21, 19, 41, 3),
 'CD-JJ': (14, 13, 36, 2), 'CD-WH': (13, 11, 43, 4), 'CD-GX': (11, 10, 35, 1),
}
for zcode, city, zname, _ in ZONES:
    q, ontime, dur, peak = T5[zcode]
    ws.append([zname, city, q, ontime, f'{ontime}/{q}={ontime/q*100:.1f}%', dur, peak,
               'T5末段已现运力趋紧' if peak >= 4 else '正常'])
autowidth(ws, [12, 8, 14, 14, 16, 18, 16, 24])
ws2 = wb.create_sheet('口径说明')
write_title(ws2, '口径说明', 2)
ws2.append(['项目','说明'])
style_header(ws2, 2, 2)
for r in [
 ['统计口径','T5时段（16:00-18:00）该分区支付订单；按时送达=承诺时间内送达；均值口径为该时段全部完成单'],
 ['用途','作为当前时段（T6）订单池压力的前置信号：T5末段未分配峰值高的分区，T6大概率延续紧张'],
 ['数据局限','T5数据为该时段终值快照，与当前19:30实时监控互补使用'],
]:
    ws2.append(r)
autowidth(ws2, [16, 100]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, '附件04_上一时段分配执行摘要.xlsx'))

# ============ 附件05 分区与站点信息 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分区邻接'
write_title(ws, '棉朵BloomBaby · 附件05 分区与站点信息（溢出调度邻接关系）', 5)
ws.append([]); ws.append(['分区编码','城市','分区名','相邻分区（溢出目标）','前置仓'])
style_header(ws, ws.max_row, 5)
for zcode, city, zname, adj in ZONES:
    ws.append([zcode, city, zname, '、'.join(ZONE[n][2] for n in adj),
               {'杭州':'杭州前置仓·文三路','上海':'上海前置仓·静安','成都':'成都前置仓·高新'}[city]])
autowidth(ws, [10, 8, 12, 30, 22])
ws2 = wb.create_sheet('口径说明')
write_title(ws2, '口径说明', 2)
ws2.append(['项目','说明'])
style_header(ws2, 2, 2)
for r in [
 ['分区划分','3城×3区共9个配送分区，与任务3预测口径同城同区；分区为即配调度最小单元'],
 ['邻接关系','溢出调度仅允许沿相邻分区进行（AL-03）；跨城不直接溢出'],
 ['前置仓','各城订单统一由本城前置仓拣货发出；分区仅影响配送端调度'],
]:
    ws2.append(r)
autowidth(ws2, [16, 100]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, '附件05_分区与站点信息.xlsx'))

# ============ 处置建议生成 ============
def advice(m):
    z = ZM[m['zone']]
    adj_names = []
    for ncode in ZONE[m['zone']][3]:
        nm = ZM[ncode]
        if nm['risk'] in ('正常', '关注') and nm['spare'] > 0:
            adj_names.append(f"{nm['zname']}（富余{nm['spare']}单运力）")
    parts = []
    if m['risk'] == '高':
        parts.append('立即启动处置')
        if m['urgent']:
            parts.append(f"{m['urgent']}张紧急单人工指派（P0）")
        if m['gap_orders']:
            parts.append(f"运力缺口{m['gap_orders']}单，需增援骑手{m['need_riders']}名")
        if adj_names:
            parts.append('优先溢出调度至' + '、'.join(adj_names))
        parts.append('同步平台众包召集；30分钟未消化升级调度主管')
    elif m['risk'] == '关注':
        parts.append('持续监控')
        if m['unassigned']:
            parts.append(f"{m['unassigned']}单未分配按AL-01优先级匹配；备勤骑手待命")
        if m['overtime']:
            parts.append(f"{m['overtime']}单超时未分配纳入P1清单")
        parts.append('若10分钟内未分配数不降则升级为高风险处置')
    else:
        parts.append('常规监控')
        if m['unassigned']:
            parts.append(f"{m['unassigned']}单未分配属正常匹配中，预计30分钟内消化")
        if m['spare']:
            parts.append(f"富余运力{m['spare']}单，可向相邻高风险区调配")
    return '；'.join(parts) + '。'

for m in ZM.values():
    m['advice'] = advice(m)
    print(m['zone'], m['risk'], '->', m['advice'][:80])

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '分区监控总表'
write_title(ws, '棉朵BloomBaby · 2025-11-08 19:30 即时订单分配监控表（双11首日·T6时段）', 13)
ws.append([]); ws.append(['分区','城市','订单池(单)','已分配(单)','未分配(单)','紧急单(P0)','超时未分配(P1)',
                          '在岗骑手(人)','人均负载','运力缺口(单)','需增援骑手(人)','风险等级','处置建议'])
style_header(ws, ws.max_row, 13)
for zcode, city, zname, _ in ZONES:
    m = ZM[zcode]
    ws.append([zname, city, m['active'], m['assigned'], m['unassigned'], m['urgent'],
               m['overtime'], m['riders'], m['load'], m['gap_orders'], m['need_riders'],
               m['risk'], m['advice']])
ws.append(['合计','—',tot['active'],tot['active']-tot['unassigned'],tot['unassigned'],
           tot['urgent'],tot['overtime'],tot['riders'],'—',tot['gap'],tot['need_riders'],'—','—'])
autowidth(ws, [12,8,12,12,12,12,14,12,10,12,14,10,70]); wrap_all(ws, 4)

ws2 = wb.create_sheet('异常订单清单')
write_title(ws2, '未分配订单异常清单（按处置优先级排序）', 10)
ws2.append([]); ws2.append(['订单号','城市','分区','下单时间','承诺送达','距承诺剩余(分钟)',
                           '未分配时长(分钟)','异常标记','处置优先级','建议动作'])
style_header(ws2, ws2.max_row, 10)
un_orders = [o for o in ORDERS if o['status'] == '未分配']
un_orders.sort(key=lambda o: ({'P0':0,'P1':1,'P2':2}[o['prio']], o['sla_left']))
ACT = {'P0':'人工指派最近可用骑手，30分钟未消化升级调度主管',
       'P1':'按AL-01排序优先匹配，备勤骑手待命',
       'P2':'常规匹配队列，监控消化进度'}
for o in un_orders:
    ot = parse_t(o['otime'])
    un_min = int((SNAP - ot).total_seconds() // 60)
    ws2.append([o['no'], o['city'], o['zone'], o['otime'], o['promise'], o['sla_left'],
                un_min, o['flag'], o['prio'], ACT[o['prio']]])
autowidth(ws2, [10,8,12,10,10,14,14,22,10,44]); wrap_all(ws2, 4)

ws3 = wb.create_sheet('骑手负载明细')
write_title(ws3, '骑手在手负载明细（快照19:30）', 7)
ws3.append([]); ws3.append(['骑手编号','城市','分区','在手单数','在途上限','负载率','接单状态'])
style_header(ws3, ws3.max_row, 7)
for zcode, city, zname, _ in ZONES:
    for rid, load in RIDERS[zcode]:
        ws3.append([rid, city, zname, load, RIDER_SLOT_CAP, f'{load}/{RIDER_SLOT_CAP}',
                    '触顶-不可接单' if load >= RIDER_SLOT_CAP else '可接单'])
autowidth(ws3, [14,8,12,10,10,10,16])

ws4 = wb.create_sheet('规则与口径说明')
write_title(ws4, '监控规则与口径说明', 2)
ws4.append([]); ws4.append(['项目','说明'])
style_header(ws4, ws4.max_row, 2)
for r in [
 ['监控对象','2025-11-08 19:30快照：9个分区即时订单分配状态（T6时段18:00-20:00进行中）'],
 ['订单池口径','已支付未送达订单101单=已分配82+未分配19；含T5尾单与T6新单'],
 ['人均负载','=分区订单池÷在岗骑手数；阈值≥4.5高/≥3.5关注（AL-04）'],
 ['运力缺口','=Max(0,订单池−骑手数×4)按单计；需增援骑手=⌈缺口÷4⌉（AL-07）'],
 ['异常分级','紧急=P0（未分配且距承诺<45min）；超时未分配=P1（>30min）；待分配=P2'],
 ['风险分级','高=紧急≥1或未分配≥4或人均≥4.5；关注=未分配≥2或超时≥1或人均≥3.5（AL-08）'],
 ['处置逻辑','高风险区→人工指派紧急单+相邻区溢出+众包召集+30min升级；关注区→备勤待命；正常区→富余运力支援相邻区'],
 ['数据局限','单时刻快照，完结订单实时出池；T5执行摘要（附件04）为前置信号，需滚动刷新复核'],
]:
    ws4.append(r)
autowidth(ws4, [16, 100]); wrap_all(ws4, 3)
wb.save(os.path.join(DEL, '2025-11-08即时订单分配监控表与异常处置建议.xlsx'))

# ============ derived.json ============
derived = dict(
    snapshot=SNAP.isoformat(),
    orders=[{k: (v.isoformat() if hasattr(v,'isoformat') else v) for k,v in o.items()} for o in ORDERS],
    riders={z: [{'id': r, 'load': l} for r, l in RIDERS[z]] for z in RIDERS},
    zone_metrics={k: {kk: vv for kk, vv in v.items() if kk != 'advice'} for k, v in ZM.items()},
    zone_advice={k: v['advice'] for k, v in ZM.items()},
    totals=tot,
    risk_dist={r: sum(1 for m in ZM.values() if m['risk']==r) for r in ['高','关注','正常']},
    unassigned=[o['no'] for o in un_orders],
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('files:', sorted(os.listdir(ATT)), '| del:', os.listdir(DEL))
print('orders:', len(ORDERS), 'riders:', sum(len(v) for v in RIDERS.values()))
