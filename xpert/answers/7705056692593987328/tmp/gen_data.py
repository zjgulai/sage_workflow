#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056692593987328 · 国际履约工作流/跟踪跨境订单交付
场景：双11启动(11-08)前最后一个工作日 2025-11-07 18:00(UTC+8)，
履约运营对10-30~11-07全部84单做在途订单交付跟踪周报。
口径：节点扫描流水+承诺/计划日期+承运商EDD → 状态分类/滞留超时/预计延误/风险分级。
产出：attachments 5份 + tmp/tracking-derived.json（deliverable由build_deliverable.py生成）
所有 golden 数字由 wave26_common 确定性计算，可由附件复算。
"""
import json, os, sys, zlib
from collections import Counter, defaultdict
from datetime import datetime, timedelta
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import openpyxl
from xlsx_common import write_title, style_header, autowidth, wrap_all
from wave26_common import (build_universe, CH_NAME, CH_WH, WH_NAME, WH_CUTOFF, CH_CTRY,
                            ZONES, ZONE_NAME, TRANSIT, METHODS, METHOD_TIER,
                            CH_SHIPBY, CH_PROMISE, SKU_W, SKU_NAME,
                            PEAK_START, PEAK_END, D, DT)

BASE = '/Users/pray/project/xpert/answers/7705056692593987328'
ATT = os.path.join(BASE, 'attachments'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(TMP, exist_ok=True)

orders = build_universe()
SNAP = DT('2025-11-07 18:00')
SNAP_S = '2025-11-07 18:00'
assert len(orders) == 84, len(orders)
assert max(o['order_dt'] for o in orders) <= SNAP

# 渠道→末端承运商/币种/站点映射（附件01/02用）
CARRIER = {'AMZ-US':'FedEx','AMZ-DE':'DHL eCommerce','AMZ-UK':'DHL eCommerce',
           'TT-US':'FedEx','TT-UK':'DHL eCommerce','ML-MX':'云途物流',
           'SF-US':'FedEx','SF-EU':'DHL eCommerce'}
CCY = {'AMZ-US':'USD','AMZ-DE':'EUR','AMZ-UK':'GBP','TT-US':'USD','TT-UK':'GBP',
       'ML-MX':'MXN','SF-US':'USD','SF-EU':'EUR'}
STATION = {'N1':'OMS订单系统','N2':'仓库拣货线','N3':'承运商揽收网点',
           'N4':'承运商分拨中心','N5':'末端派送站点'}

def tno(no):
    return 'TRK' + str(zlib.crc32(no.encode()) % 10**10).zfill(10)

# ============ 跟踪判定（与附件03规则一致） ============
def node_status(o):
    n = o['nodes']
    if n['lost']: return 'LOST'
    if n['addr_fail']: return 'ADDR_FAIL'
    dl = n['delivered']
    if dl and dl <= SNAP: return 'DELIVERED'
    if n['out_for_delivery'] and n['out_for_delivery'] <= SNAP: return 'OUT_FOR_DELIVERY'
    if n['shipped'] and n['shipped'] <= SNAP: return 'IN_TRANSIT'
    if n['picked'] and n['picked'] <= SNAP: return 'PICKED'
    return 'CONFIRMED'

STATUS_CN = {'DELIVERED':'已签收','OUT_FOR_DELIVERY':'派送中','IN_TRANSIT':'干线在途',
             'PICKED':'已拣货','CONFIRMED':'已确认','LOST':'干线丢失','ADDR_FAIL':'地址异常拦截'}

def eval_order(o):
    """返回 dict(status_cn, flags[list], risk, edd)
    事件类判定仅对 快照时点已发生(<=SNAP) 的扫描生效；
    计划类判定对滞留在节点前的订单生效。"""
    n = o['nodes']; st = node_status(o)
    flags = []
    picked = n['picked'] if n['picked'] and n['picked'] <= SNAP else None
    shipped = n['shipped'] if n['shipped'] and n['shipped'] <= SNAP else None
    outfd = n['out_for_delivery'] if n['out_for_delivery'] and n['out_for_delivery'] <= SNAP else None
    delivered = n['delivered'] if n['delivered'] and n['delivered'] <= SNAP else None
    # TRK-03 拣货滞留：已拣货且实际拣货时间 > 拣货计划日18:00
    pp = o['pick_plan']
    pick_lim = datetime(pp.year, pp.month, pp.day, 18, 0)
    if picked and picked > pick_lim:
        flags.append('PICK_OVER')
    # TRK-03b 拣货计划已过：仍处已确认且拣货计划日<快照日
    if st == 'CONFIRMED' and o['pick_plan'] < SNAP.date():
        flags.append('PICK_PLAN_PASSED')
    # TRK-04 发运滞留：已揽收且实际揽收日期 > 发运计划日
    if shipped and shipped.date() > o['dispatch']:
        flags.append('SHIP_OVER')
    # TRK-04b 发运计划已过：已拣货未揽收且发运计划日<快照日
    if st == 'PICKED' and o['dispatch'] < SNAP.date():
        flags.append('SHIP_PLAN_PASSED')
    # TRK-05 发货超时：实际揽收日期 > 渠道ship-by日
    if shipped and shipped.date() > o['ship_by']:
        flags.append('SHIP_LATE')
    # TRK-06 派送滞留：派送中且停留>末端时限(US/EU 72h / MX 48h)
    if st == 'OUT_FOR_DELIVERY' and outfd:
        lim_h = 48 if o['country'] == 'MX' else 72
        if (SNAP - outfd).total_seconds() / 3600 > lim_h:
            flags.append('LASTMILE_OVER')
    # TRK-07 承运商EDD（仅已揽收订单有值）> 承诺送达日
    edd = o.get('edd')
    if edd and edd > o['promised'] and st not in ('DELIVERED','LOST','ADDR_FAIL'):
        flags.append('EDD_LATE')
    # TRK-08a 已签收超期：签收日 > 承诺日
    if st == 'DELIVERED' and delivered and delivered.date() > o['promised']:
        flags.append('DLV_LATE')
    # TRK-08b 承诺已过未签收：承诺日 < 快照日 且未签收/非异常终态
    if st not in ('DELIVERED','LOST','ADDR_FAIL') and o['promised'] < SNAP.date():
        flags.append('PROMISE_PASSED')
    # TRK-09 风险分级
    if st in ('LOST','ADDR_FAIL') or 'DLV_LATE' in flags or 'PROMISE_PASSED' in flags:
        risk = 'RED'
    elif flags:
        risk = 'YELLOW'
    else:
        risk = 'GREEN'
    return dict(status=st, status_cn=STATUS_CN[st], flags=flags, risk=risk, edd=edd)

# EDD：仅对快照时点已揽收(≤SNAP)订单提供承运商预计送达日；
# EDD = 承诺日 + max(0, 实际揽收日-发运计划日)；未揽收/丢件/拦截 = 空
for o in orders:
    n = o['nodes']
    shipped_eff = n['shipped'] if n['shipped'] and n['shipped'] <= SNAP else None
    if n['lost'] or n['addr_fail'] or not shipped_eff:
        o['edd'] = None
    else:
        slip_d = max(0, (shipped_eff.date() - o['dispatch']).days)
        o['edd'] = o['promised'] + timedelta(days=slip_d)
    o['track_no'] = tno(o['order_no'])
    o.update(eval_order(o))

# 汇总统计
def cnt_status(sub): return Counter(o['status'] for o in sub)
STAT = {k: dict(Counter(o['risk'] for o in orders if o['status']==k)) for k in
        ['DELIVERED','OUT_FOR_DELIVERY','IN_TRANSIT','PICKED','CONFIRMED','LOST','ADDR_FAIL']}
RISK_ALL = Counter(o['risk'] for o in orders)
FLAG_ALL = Counter(f for o in orders for f in o['flags'])
DLV = [o for o in orders if o['status']=='DELIVERED']
DLV_ON = [o for o in DLV if o['nodes']['delivered'].date() <= o['promised']]
RED_LIST = [o for o in orders if o['risk']=='RED']
YEL_LIST = [o for o in orders if o['risk']=='YELLOW']
EXC = [o for o in orders if o['issue'] != 'on_time']

print('status:', dict(Counter(o['status'] for o in orders)))
print('risk:', dict(RISK_ALL), 'flags:', dict(FLAG_ALL))
print('delivered:', len(DLV), 'on-time:', len(DLV_ON), f'{len(DLV_ON)/len(DLV)*100:.2f}%')
print('red:', [(o['order_no'], o['status_cn'], o['flags']) for o in RED_LIST])
print('yellow n=', len(YEL_LIST))

# ============ 附件01 在途订单总表 ============
def build_att01():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '在途订单总表'
    write_title(ws, '在途订单总表（下单2025-10-30~11-07，跟踪快照2025-11-07 18:00 UTC+8）', 16)
    ws.append([])
    ws.append(['数据口径', 'OMS履约订单池全部在产订单84单；承诺/计划日期按附件04规则预计算；承运商预计送达日(EDD)仅对快照时点已揽收订单提供，口径见附件03 TRK-07，未揽收/丢件/拦截为空；金额=ΣSKU零售价USD×数量', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', ''])
    ws.append([])
    hdr = ['订单号','物流跟踪号','渠道','国家/站点','目的区域','履约仓','末端承运商','商品明细',
           '订单总重kg','配送方式','订单金额','币种','下单时间','T0截单日','拣货计划日','发运计划日',
           '承诺送达日','渠道发货时限日','送达承诺上限(天)','承运商预计送达日']
    ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
    for o in orders:
        ws.append([o['order_no'], o['track_no'], o['ch_name'], o['country'], o['zone_name'],
                   o['wh_name'], CARRIER[o['ch']], o['item_str'], o['total_w'], o['method_name'],
                   o['amount'], CCY[o['ch']], o['order_dt'].strftime('%Y-%m-%d %H:%M'),
                   o['t0'].isoformat(), o['pick_plan'].isoformat(), o['dispatch'].isoformat(),
                   o['promised'].isoformat(), o['ship_by'].isoformat(), o['promise_lim'],
                   o['edd'].isoformat() if o['edd'] else '—'])
    ws.append([])
    ws.append(['合计', '', '', '', '', '', '', '', round(sum(o['total_w'] for o in orders),1), '',
               round(sum(o['amount'] for o in orders),2), '', '', '', '', '', '', '', '', len(orders)])
    autowidth(ws, [20,14,15,9,14,17,14,30,9,9,10,7,17,11,11,11,11,12,13,12])
    wrap_all(ws, 4)
    wb.save(os.path.join(ATT, '附件01_在途订单总表.xlsx'))

# ============ 附件02 节点扫描事件流水 ============
def build_att02():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '节点扫描流水'
    write_title(ws, '跨境订单节点扫描事件流水（截至快照2025-11-07 18:00，仅含已发生事件）', 8)
    ws.append([])
    ws.append(['口径', 'N1订单确认→N2拣货完成→N3发货揽收→N4派送中→N5已签收；快照后事件不列入；丢件/地址拦截单在对应节点后终止并登记异常事件', '', '', '', '', '', '', ''])
    ws.append([])
    hdr = ['订单号','物流跟踪号','节点','节点名称','实际扫描时间(UTC+8)','操作站点','承运商单号','事件备注']
    ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
    NODE_EVENTS = [('N1','订单确认','confirmed','OMS订单系统'),
                   ('N2','拣货完成','picked','仓库拣货线'),
                   ('N3','发货揽收','shipped','承运商揽收网点'),
                   ('N4','派送中','out_for_delivery','承运商分拨中心'),
                   ('N5','已签收','delivered','末端派送站点')]
    n_ev = 0
    for o in orders:
        n = o['nodes']
        for code, name, key, st in NODE_EVENTS:
            ts = n[key]
            if ts is None or ts > SNAP: continue
            note = ''
            if code == 'N5' and ts.date() > o['promised']:
                note = '签收日晚于承诺送达日'
            ws.append([o['order_no'], o['track_no'], code, name,
                       ts.strftime('%Y-%m-%d %H:%M'), STATION[code] + '·' + o['wh_name'][:4],
                       o['track_no'], note]); n_ev += 1
        # 异常事件
        if n['lost']:
            ws.append([o['order_no'], o['track_no'], 'EX','干线丢失异常',
                       (n['out_for_delivery'] or n['shipped'] or n['picked']).strftime('%Y-%m-%d %H:%M') if (n['out_for_delivery'] or n['shipped'] or n['picked']) else SNAP_S,
                       '承运商理赔系统', o['track_no'], '承运商回传丢件，已发起索赔']); n_ev += 1
        if n['addr_fail']:
            ws.append([o['order_no'], o['track_no'], 'EX','地址异常发货前拦截',
                       n['picked'].strftime('%Y-%m-%d %H:%M'), '仓库客服校验', o['track_no'],
                       '收件地址校验失败，退回客服核实']); n_ev += 1
    autowidth(ws, [20,14,7,16,19,20,14,30]); wrap_all(ws, 8)
    print('scan events:', n_ev)
    wb.save(os.path.join(ATT, '附件02_节点扫描事件流水.xlsx'))

# ============ 附件03 跟踪判定规则 ============
def build_att03():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '跟踪判定规则'
    write_title(ws, '在途订单交付跟踪判定规则（TRK-2025-11版，快照2025-11-07 18:00 UTC+8适用）', 4)
    ws.append([]); ws.append(['规则编号','规则类别','规则内容','判定参数/阈值'])
    style_header(ws, ws.max_row, 4)
    for r in [
     ('TRK-00','快照原则','跟踪判定以快照时点2025-11-07 18:00(UTC+8)为界：节点扫描时间≤快照视为已发生事件，>快照不作为已发生事实；计划类判定仅依据已发生事件与计划日期','快照时点见报告标题与附件01'),
     ('TRK-01','状态分类','按最新节点扫描时间与快照时点判定订单所处节点：N5≤快照→已签收；N4≤快照<N5→派送中；N3≤快照<N4→干线在途；N2≤快照<N3→已拣货；N1≤快照<N2→已确认；登记丢件→干线丢失；登记地址拦截→地址异常拦截','快照=2025-11-07 18:00(UTC+8)；事件时间见附件02'),
     ('TRK-02','节点定义','N1订单确认(OMS)/N2拣货完成(仓库)/N3发货揽收(承运商)/N4派送中(承运商分拨)/N5已签收(末端派送)','节点口径见附件02'),
     ('TRK-03','拣货滞留','已拣货(≤快照)且实际拣货完成时间 > 拣货计划日18:00(UTC+8) → 触发「拣货滞留」黄标','拣货计划日见附件01；阈值=计划日18:00'),
     ('TRK-03b','拣货计划已过','状态=已确认 且 拣货计划日<快照日期 → 触发「拣货计划已过未拣货」黄标','适用于滞留在拣货前的订单'),
     ('TRK-04','发运滞留','已揽收(≤快照)且实际发货揽收日期 > 发运计划日 → 触发「发运滞留」黄标','发运计划日=附件01发运计划日'),
     ('TRK-04b','发运计划已过','状态=已拣货(未揽收) 且 发运计划日<快照日期 → 触发「发运计划已过未发货」黄标','适用于滞留在揽收前的订单'),
     ('TRK-05','发货超时','已揽收(≤快照)且实际发货揽收日期 > 渠道发货时限日(ship-by) → 触发「发货超时」黄标(渠道考核红线)','ship-by见附件01/附件04'),
     ('TRK-06','派送滞留','状态=派送中 且 快照-派送中扫描时间 > 末端派送时限 → 触发「派送滞留」黄标','末端时限：美国/欧洲72小时、墨西哥48小时'),
     ('TRK-07','预计延误','承运商预计送达日(EDD)>承诺送达日 且订单未签收/非异常终态 → 触发「预计延误」黄标','EDD仅对已揽收(≤快照)订单提供；口径=承诺日+max(0,实际揽收日-发运计划日)天数；未揽收/丢件/拦截订单EDD为空'),
     ('TRK-08','承诺超期','①已签收且签收日期>承诺送达日→「签收超期」；②承诺送达日<快照日期且未签收(非丢件/拦截)→「承诺已过未签收」','两者均为红色异常'),
     ('TRK-09','风险分级','红色=干线丢失/地址异常拦截/签收超期/承诺已过未签收任一命中；黄色=未命中红色但命中TRK-03~07任一黄标；绿色=其余','红>黄>绿取最高级；已签收订单的黄标表示历史节点违规记录'),
     ('TRK-10','处置矩阵','红色→当日客服主动触达买家+承运商理赔/催派工单+评估渠道时效补偿；黄色→每24h复查节点进展，48h未改善升级红色；绿色→每日例行巡检','升级时限以小时计'),
    ]: ws.append(list(r))
    autowidth(ws, [10,14,95,42]); wrap_all(ws, 4)
    wb.save(os.path.join(ATT, '附件03_跟踪判定规则.xlsx'))

# ============ 附件04 渠道时效与干线参数 ============
def build_att04():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道与干线参数'
    write_title(ws, '渠道承诺规则与干线运输时效矩阵（跟踪判定参数源）', 6)
    ws.append([])
    ws.append(['A. 渠道规则','','','','',''])
    ws.append(['渠道','履约仓','ship-by(工作日)','送达承诺上限-标准件(天)','送达承诺上限-大件(天)','币种'])
    style_header(ws, ws.max_row, 6)
    for ch in ['AMZ-US','AMZ-DE','AMZ-UK','TT-US','TT-UK','ML-MX','SF-US','SF-EU']:
        std, fr = CH_PROMISE[ch]
        ws.append([CH_NAME[ch], WH_NAME[CH_WH[ch]], CH_SHIPBY[ch], std, fr, CCY[ch]])
    ws.append([])
    ws.append(['B. 仓库截单','截单时间(当地)','说明','','',''])
    ws.append(['WH-US 美西仓','12:00','下单≤截单且当日工作日→当日T0','','',''])
    ws.append(['WH-EU 欧洲仓','15:00','同上','','',''])
    ws.append(['WH-MX 墨西哥仓','11:00','同上','','',''])
    ws.append([])
    ws.append(['C. 干线自然日数(发运仓×目的区域×配送方式)','E小包','S标准','D大件','',''])
    style_header(ws, ws.max_row, 6)
    ws.append(['WH-US→US-W/C/E','4/5/6','3/4/5','7/8/9','',''])
    ws.append(['WH-EU→EU-DE/EU-UK/EU-OT','3/4/5','2/3/4','6/7/8','',''])
    ws.append(['WH-MX→MX-CM/MX-R','2/4','1/3','4/6','',''])
    ws.append([])
    ws.append(['D. 配送方式判定','任一商品≥5.0kg或订单总重≥8.0kg→D大件货运；总重≥2.0kg→S标准快递；否则E小包经济','','','',''])
    ws.append(['E. 双11高峰','T0∈[2025-11-08,11-21]发运日+1工作日；本快照时点尚未进入高峰','','','',''])
    autowidth(ws, [34,14,12,20,20,8]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件04_渠道时效与干线参数.xlsx'))

# ============ 附件05 异常事件登记 ============
def build_att05():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '异常事件登记'
    write_title(ws, '异常事件登记（issue≠on_time订单20单，跟踪快照2025-11-07 18:00）', 9)
    ws.append([])
    ws.append(['口径', '登记仓内异常/承运商异常事件；异常类型供跟踪报告归因引用；on_time订单无登记', '', '', '', '', '', '', ''])
    ws.append([])
    hdr = ['订单号','渠道','异常类型','异常原因分类','发生节点','登记时间','责任方','当前状态','处置进展']
    ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
    ISSUE_META = {
     'pick_delay':   ('仓库作业异常','拣货延误','N2拣货完成','仓库','进行中','已恢复，影响发运计划'),
     'pack_delay':   ('仓库作业异常','打包延误','N3发货揽收','仓库','进行中','打包线已加人'),
     'pickup_late':  ('承运商异常','承运商揽收延误','N3发货揽收','承运商','进行中','已协调晚间补揽'),
     'linehaul_slow':('干线运输异常','干线运输延误','N4派送中','承运商','进行中','干线时效监控中'),
     'customs_hold': ('清关异常','海关清关延误','N4派送中','清关行','进行中','补充单证处理中'),
     'lastmile_slow':('末端派送异常','末端派送延误','N5已签收','末端承运商','已关闭','已签收，时效考核记录'),
     'stockout_delay':('库存异常','库存缺货延误','N2拣货完成','仓库/供应链','进行中','紧急补货中'),
     'dispatch_backlog':('仓库作业异常','仓库发货积压','N3发货揽收','仓库','进行中','加班发货中'),
     'lost':         ('干线异常','干线丢件','干线在途','承运商','已升级','索赔单已提交'),
     'address_fail': ('买家信息异常','地址异常发货前拦截','N2拣货完成','客服','待处理','待买家确认地址'),
    }
    for o in EXC:
        meta = ISSUE_META[o['issue']]
        n = o['nodes']
        # 登记时间=该异常对应节点的已发生(≤快照)扫描；节点事件未发生则记快照时点
        cands = [n[k] for k in ('shipped','picked','confirmed') if n[k] and n[k] <= SNAP]
        node_ts = max(cands) if cands else SNAP
        ws.append([o['order_no'], o['ch_name'], meta[0], meta[1], meta[2],
                   node_ts.strftime('%Y-%m-%d %H:%M') if node_ts else SNAP_S,
                   meta[3], meta[4], meta[5]])
    autowidth(ws, [20,15,14,18,14,19,10,14,26]); wrap_all(ws, 9)
    wb.save(os.path.join(ATT, '附件05_异常事件登记.xlsx'))

# ============ 生成附件 ============
build_att01(); build_att02(); build_att03(); build_att04(); build_att05()
print('attachments saved')

# ============ derived.json ============
def iso(x): return x.isoformat() if x else None
DERIVED = []
for o in orders:
    n = o['nodes']
    DERIVED.append({
        'order_no': o['order_no'], 'ch': o['ch'], 'ch_name': o['ch_name'],
        'zone': o['zone_name'], 'method': o['method_name'], 'total_w': o['total_w'],
        'amount': o['amount'], 'order_dt': iso(o['order_dt']),
        't0': iso(o['t0']), 'pick_plan': iso(o['pick_plan']), 'dispatch': iso(o['dispatch']),
        'promised': iso(o['promised']), 'ship_by': iso(o['ship_by']), 'promise_lim': o['promise_lim'],
        'edd': iso(o['edd']), 'track_no': o['track_no'], 'issue': o['issue'],
        'nodes': {k: iso(n[k]) for k in ['confirmed','picked','shipped','out_for_delivery','delivered']},
        'lost': n['lost'], 'addr_fail': n['addr_fail'], 'slip_h': n['slip_h'],
        'status': o['status'], 'status_cn': o['status_cn'], 'flags': o['flags'],
        'risk': o['risk'],
    })
json.dump({'snapshot': SNAP_S, 'orders': DERIVED,
           'summary': {'total': len(orders), 'risk': dict(RISK_ALL), 'flags': dict(FLAG_ALL),
                       'status': dict(Counter(o['status'] for o in orders)),
                       'delivered': len(DLV), 'dlv_on_time': len(DLV_ON),
                       'exc': len(EXC)}},
          open(os.path.join(TMP, 'tracking-derived.json'), 'w'), ensure_ascii=False, indent=1)
print('derived.json saved;', len(DERIVED), 'orders')
