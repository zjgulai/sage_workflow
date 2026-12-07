#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037509497720612 核验商品在途订单（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby「云柔纱布安抚巾」批次BP-2025-08主动召回（印花部位可萃取重金属超标），
# 逆向物流全链路核验：客户通知触达→退回在途→退仓验收→退款核销四环节闭环台账。
# 30单40件，规则RC-01~08自成体系，全部数字可由附件独立复算。
import json, os, sys
from datetime import date, timedelta
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BASE = date(2025, 12, 5)          # 核验基准日
BASE_S = '2025-12-05'
RECALL = date(2025, 11, 19)       # 召回启动日（监管备案+公告）
RECALL_S = '2025-11-19'
SKU = '云柔纱布安抚巾'
BATCH = 'BP-2025-08'              # 召回批次（生产日2025-08-14）
PRICE = 89.0                      # 召回单价（原路退款口径）
TRANSIT_SLA = 7                   # 在途正常上限（天）
PENDING_SLA = 14                  # 触达后未寄回窗口（天）
REFUND_SLA = 3                    # 验收/确认后退款时限（工作日，按自然日近似）


def d(s):
    return date(*map(int, s.split('-')))


def ds(x):
    return x.isoformat() if x else '—'


# ============ 1. 售出订单数据（附件01底账） ============
# (订单号, 渠道, 客户ID, 件数, 下单日期, bucket)
# bucket: closed退仓闭环 / qc_short短缺异常 / qc_wrongbatch批次不符 / transit在途正常 /
#         transit_late在途滞留 / pending待退回(窗口内) / pending_late逾期未退 /
#         unreachable未触达 / discarded丢弃确认闭环
CH = {'ZY': '自营商城', 'TM': '天猫旗舰', 'JD': '京东旗舰'}
ORDERS = [
    ('RT-8001', 'ZY', 'C-4001', 1, '2025-09-18', 'closed'),
    ('RT-8002', 'TM', 'C-4002', 2, '2025-09-25', 'closed'),
    ('RT-8003', 'JD', 'C-4003', 1, '2025-10-02', 'closed'),
    ('RT-8004', 'ZY', 'C-4004', 1, '2025-10-08', 'closed'),
    ('RT-8005', 'TM', 'C-4005', 2, '2025-10-11', 'closed'),
    ('RT-8006', 'JD', 'C-4006', 1, '2025-10-15', 'closed'),
    ('RT-8007', 'ZY', 'C-4007', 1, '2025-10-18', 'closed'),
    ('RT-8008', 'TM', 'C-4008', 2, '2025-10-21', 'closed'),
    ('RT-8009', 'JD', 'C-4009', 1, '2025-10-25', 'closed'),
    ('RT-8010', 'ZY', 'C-4010', 1, '2025-10-28', 'closed'),
    ('RT-8011', 'TM', 'C-4011', 2, '2025-10-31', 'closed'),
    ('RT-8012', 'JD', 'C-4012', 1, '2025-11-03', 'closed'),
    ('RT-8013', 'ZY', 'C-4013', 1, '2025-11-06', 'closed'),
    ('RT-8014', 'TM', 'C-4014', 2, '2025-11-09', 'closed'),
    ('RT-8015', 'JD', 'C-4015', 1, '2025-11-12', 'closed'),
    ('RT-8016', 'ZY', 'C-4016', 2, '2025-11-14', 'qc_short'),
    ('RT-8017', 'TM', 'C-4017', 1, '2025-11-15', 'qc_wrongbatch'),
    ('RT-8018', 'JD', 'C-4018', 1, '2025-11-16', 'transit'),
    ('RT-8019', 'ZY', 'C-4019', 1, '2025-11-17', 'transit'),
    ('RT-8020', 'TM', 'C-4020', 2, '2025-10-30', 'transit'),
    ('RT-8021', 'JD', 'C-4021', 1, '2025-11-10', 'transit'),
    ('RT-8022', 'ZY', 'C-4022', 1, '2025-11-13', 'transit_late'),
    ('RT-8023', 'TM', 'C-4023', 1, '2025-11-11', 'pending'),
    ('RT-8024', 'JD', 'C-4024', 2, '2025-11-08', 'pending'),
    ('RT-8025', 'ZY', 'C-4025', 1, '2025-11-05', 'pending'),
    ('RT-8026', 'TM', 'C-4026', 2, '2025-10-22', 'pending_late'),
    ('RT-8027', 'JD', 'C-4027', 1, '2025-10-26', 'pending_late'),
    ('RT-8028', 'ZY', 'C-4028', 1, '2025-09-29', 'unreachable'),
    ('RT-8029', 'TM', 'C-4029', 2, '2025-10-05', 'unreachable'),
    ('RT-8030', 'JD', 'C-4030', 1, '2025-11-16', 'discarded'),
]
N_ORD = len(ORDERS)                      # 30
N_UNIT = sum(o[3] for o in ORDERS)       # 40
assert N_ORD == 30 and N_UNIT == 40

# 通知触达（附件02）：(波次, 首次通知日期, 短信, APP推送, 人工外呼, 触达结论)
NOTIFY = {}
_closed_nd = {'RT-8001': '2025-11-19', 'RT-8002': '2025-11-19', 'RT-8003': '2025-11-19',
              'RT-8004': '2025-11-19', 'RT-8005': '2025-11-19', 'RT-8006': '2025-11-19',
              'RT-8007': '2025-11-19', 'RT-8008': '2025-11-19', 'RT-8009': '2025-11-19',
              'RT-8010': '2025-11-19', 'RT-8011': '2025-11-20', 'RT-8012': '2025-11-20',
              'RT-8013': '2025-11-20', 'RT-8014': '2025-11-20', 'RT-8015': '2025-11-20',
              'RT-8016': '2025-11-20', 'RT-8017': '2025-11-20',
              'RT-8018': '2025-11-21', 'RT-8019': '2025-11-21', 'RT-8020': '2025-11-21',
              'RT-8021': '2025-11-21', 'RT-8022': '2025-11-21',
              'RT-8026': '2025-11-19', 'RT-8027': '2025-11-20',
              'RT-8030': '2025-11-20'}
for oid, nd in _closed_nd.items():
    NOTIFY[oid] = (1, nd, '送达已读', '已读', '接通确认', '已触达')
# 二波：联系方式缺失订单，渠道侧补全后触达
for oid, nd in {'RT-8023': '2025-12-01', 'RT-8024': '2025-12-02', 'RT-8025': '2025-11-29'}.items():
    NOTIFY[oid] = (2, nd, '送达已读', '已读', '未拨（前两通道已确认）', '已触达')
# 未触达：三通道均失败 → 升级人工外呼排班+EMS挂号信
NOTIFY['RT-8028'] = (1, '2025-11-19', '停机', '未注册', '无人接听×3', '未触达')
NOTIFY['RT-8029'] = (1, '2025-11-20', '送达未读', '未读', '无人接听×3', '未触达')
assert len(NOTIFY) == 30
N_REACH = sum(1 for v in NOTIFY.values() if v[5] == '已触达')   # 28
N_UNREACH = 30 - N_REACH                                        # 2

# 退回物流（附件03）：(退回单号, 承运商, 寄出日期, 最近扫描, 状态备注)
CARRIERS = ['顺丰速运', '中通快递', '圆通速递', '京东物流']
RET = {}
_ship = {'RT-8001': '2025-11-22', 'RT-8002': '2025-11-23', 'RT-8003': '2025-11-24',
         'RT-8004': '2025-11-22', 'RT-8005': '2025-11-25', 'RT-8006': '2025-11-26',
         'RT-8007': '2025-11-23', 'RT-8008': '2025-11-24', 'RT-8009': '2025-11-26',
         'RT-8010': '2025-11-25', 'RT-8011': '2025-11-26', 'RT-8012': '2025-11-27',
         'RT-8013': '2025-11-27', 'RT-8014': '2025-11-28', 'RT-8015': '2025-11-28',
         'RT-8016': '2025-11-24', 'RT-8017': '2025-11-23',
         'RT-8018': '2025-12-01', 'RT-8019': '2025-12-02', 'RT-8020': '2025-12-03',
         'RT-8021': '2025-12-01', 'RT-8022': '2025-11-26'}
_recv = {'RT-8001': '2025-11-24', 'RT-8002': '2025-11-26', 'RT-8003': '2025-11-27',
         'RT-8004': '2025-11-25', 'RT-8005': '2025-11-28', 'RT-8006': '2025-11-29',
         'RT-8007': '2025-11-26', 'RT-8008': '2025-11-27', 'RT-8009': '2025-11-29',
         'RT-8010': '2025-11-28', 'RT-8011': '2025-11-29', 'RT-8012': '2025-11-30',
         'RT-8013': '2025-12-01', 'RT-8014': '2025-12-01', 'RT-8015': '2025-12-02',
         'RT-8016': '2025-11-27', 'RT-8017': '2025-11-26'}
_last_scan = {'RT-8018': '2025-12-04', 'RT-8019': '2025-12-05', 'RT-8020': '2025-12-05',
              'RT-8021': '2025-12-04', 'RT-8022': '2025-11-30'}
for i, (oid, sd) in enumerate(_ship.items()):
    carrier = CARRIERS[i % 4]
    label = 'RTN-%s-%s' % (oid[3:], carrier[:2])
    if oid in _recv:
        status = '退仓已签收'
        lscan = _recv[oid]
    else:
        status = '在途滞留' if oid == 'RT-8022' else '在途正常'
        lscan = _last_scan[oid]
    RET[oid] = dict(label=label, carrier=carrier, ship=sd, lscan=lscan, status=status)
assert len(RET) == 22

# 退仓验收与退款（附件04）
QC = {}       # oid -> dict(recv, recd_qty, recd_batch, qc, note)
RF = []       # (oid, 件数, 金额, 退款日期, 流水号, 触发依据)
for oid, rd in _recv.items():
    qty = next(o[3] for o in ORDERS if o[0] == oid)
    if oid == 'RT-8016':
        QC[oid] = dict(recv=rd, recd_qty=1, recd_batch=BATCH, qc='数量短缺',
                       note='应收2件实收1件，短缺1件已建物流核查工单LOG-1201')
    elif oid == 'RT-8017':
        QC[oid] = dict(recv=rd, recd_qty=1, recd_batch='BP-2025-05', qc='批次不符',
                       note='退回件批次BP-2025-05非召回批次，验收不通过，原件已于2025-12-01退还客户')
    else:
        QC[oid] = dict(recv=rd, recd_qty=qty, recd_batch=BATCH, qc='合格', note='—')
assert len(QC) == 17

_refund_d = {'RT-8001': '2025-11-26', 'RT-8002': '2025-11-28', 'RT-8003': '2025-11-29',
             'RT-8004': '2025-11-27', 'RT-8005': '2025-11-30', 'RT-8006': '2025-12-01',
             'RT-8007': '2025-11-30', 'RT-8008': '2025-11-29', 'RT-8009': '2025-12-01',
             'RT-8010': '2025-11-30', 'RT-8011': '2025-12-02', 'RT-8012': '2025-12-02',
             'RT-8013': '2025-12-03', 'RT-8014': '2025-12-03', 'RT-8015': '2025-12-04',
             'RT-8016': '2025-11-29', 'RT-8030': '2025-11-26'}
for i, (oid, rd) in enumerate(sorted(_refund_d.items(), key=lambda kv: kv[1]), 1):
    if oid == 'RT-8030':
        n, basis = 1, '自行处置确认函'
    elif oid == 'RT-8016':
        n, basis = 1, '验收合格部分（实收1/2件）'
    else:
        n, basis = QC[oid]['recd_qty'], '退仓验收合格'
    RF.append(dict(oid=oid, units=n, amt=round(n * PRICE, 2), date=rd,
                   txn='RF-2025-%04d' % (1200 + i), basis=basis))
RF_TXN = len(RF)                                    # 17
RF_UNITS = sum(r['units'] for r in RF)              # 22
RF_AMT = round(sum(r['amt'] for r in RF), 2)        # 1958.0

# 丢弃确认（RT-8030）：通知已触达→客户反馈商品已丢弃→11-24电子签《自行处置确认函》→退款
DISCARD = {'RT-8030': dict(sign='2025-11-24', doc='《召回商品自行处置确认函》RC-CN-8030')}

# ============ 2. 逐单状态归集与闭环判定（RC-01~08） ============
res = {}
for oid, ch, cust, qty, odate, bucket in ORDERS:
    nd = NOTIFY[oid]
    notify_days = (BASE - d(nd[1])).days
    r = dict(oid=oid, ch=ch, cust=cust, qty=qty, odate=odate, ddate=ds(d(odate) + timedelta(days=3)),
             wave=nd[0], ndate=nd[1], reached=nd[5] == '已触达', notify_days=notify_days,
             ret=RET.get(oid), qc=QC.get(oid))
    r['transit_days'] = (d(r['ret']['lscan']) - d(r['ret']['ship'])).days if r['ret'] else None
    if r['ret'] and r['ret']['status'].startswith('在途'):
        r['transit_now'] = (BASE - d(r['ret']['ship'])).days   # 基准日在途天数
    else:
        r['transit_now'] = None
    # 状态归集（七类）
    if bucket == 'closed':
        rf = next(x for x in RF if x['oid'] == oid)
        late = (d(rf['date']) - d(r['qc']['recv'])).days > REFUND_SLA
        r.update(state='闭环', refund=rf, refund_late=late,
                 state_txt='退仓验收合格+退款完成' + ('（退款超时1天已催办）' if late else ''))
    elif bucket == 'qc_short':
        rf = next(x for x in RF if x['oid'] == oid)
        r.update(state='部分闭环', refund=rf, refund_late=False,
                 state_txt='实收1/2件已退款，短缺1件物流核查中（LOG-1201）')
    elif bucket == 'qc_wrongbatch':
        r.update(state='验收异常-回退待退', refund=None, refund_late=False,
                 state_txt='退回件批次不符（BP-2025-05）原件退还，召回件仍在客户处待退')
    elif bucket == 'transit':
        r.update(state='退回在途', refund=None, refund_late=False,
                 state_txt='在途%d天（≤%d天正常）' % (r['transit_now'], TRANSIT_SLA))
    elif bucket == 'transit_late':
        r.update(state='退回在途-滞留', refund=None, refund_late=False,
                 state_txt='在途%d天无新扫描（>%d天）→物流异常工单LOG-1204' % (r['transit_now'], TRANSIT_SLA))
    elif bucket == 'pending':
        r.update(state='已通知待退回', refund=None, refund_late=False,
                 state_txt='触达后第%d天（≤%d天窗口内）' % (notify_days, PENDING_SLA))
    elif bucket == 'pending_late':
        r.update(state='逾期未退', refund=None, refund_late=False,
                 state_txt='触达后%d天未寄回（>%d天）→12-04二次通知+10元补偿券' % (notify_days, PENDING_SLA))
    elif bucket == 'unreachable':
        r.update(state='未触达', refund=None, refund_late=False,
                 state_txt='三通道均失败→人工外呼排班+12-03 EMS挂号信')
    elif bucket == 'discarded':
        rf = next(x for x in RF if x['oid'] == oid)
        r.update(state='闭环', refund=rf, refund_late=False,
                 state_txt='客户确认已丢弃，11-24签处置确认函+退款完成')
    res[oid] = r

# ---- 汇总计数 ----
STATE_BUCKETS = ['闭环', '部分闭环', '验收异常-回退待退', '退回在途', '退回在途-滞留',
                 '已通知待退回', '逾期未退', '未触达']
dist = {s: [o[0] for o in ORDERS if res[o[0]]['state'] == s] for s in STATE_BUCKETS}
n_closed_ord = len(dist['闭环'])                       # 16（15退仓+1确认函）
n_ship_ord = len(RET)                                  # 22
n_ship_units = sum(res[o]['qty'] for o in RET)         # 29
n_recv_ord = len(QC)                                   # 17
n_recv_units = sum(q['recd_qty'] for q in QC.values()) # 22
n_qc_pass_units = 20 + 1                               # 合格21件（含短缺单实收1件）
n_transit_ord = len(dist['退回在途']) + len(dist['退回在途-滞留'])       # 5
n_transit_units = sum(res[o]['qty'] for s in ('退回在途', '退回在途-滞留') for o in dist[s])  # 6
n_pending_units = sum(res[o]['qty'] for o in dist['已通知待退回'])      # 4
n_late_units = sum(res[o]['qty'] for o in dist['逾期未退'])             # 3
n_unreach_units = sum(res[o]['qty'] for o in dist['未触达'])            # 3
n_open_units = n_transit_units + n_pending_units + n_late_units + n_unreach_units + 2  # 短缺1+错批1
n_recon_units = N_UNIT - n_open_units                  # 已核销22
assert n_recon_units == RF_UNITS == 22 and n_open_units == 18
late_refund = [r for r in RF if res[r['oid']].get('refund_late')]       # RT-8007
assert len(late_refund) == 1

print('== 状态分布 ==')
for s in STATE_BUCKETS:
    print(' ', s, len(dist[s]), dist[s])
print('订单%d/件数%d | 触达%d 未触达%d | 寄回%d单%d件 | 到仓%d单%d件 | 退款%d笔%d件 %.0f元 | 核销%d 未核销%d'
      % (N_ORD, N_UNIT, N_REACH, N_UNREACH, n_ship_ord, n_ship_units, n_recv_ord, n_recv_units,
         RF_TXN, RF_UNITS, RF_AMT, n_recon_units, n_open_units))
print('在途%d单%d件(滞留%d) 待退%d件 逾期%d件 未触达%d件 异常在办2件' %
      (n_transit_ord, n_transit_units, len(dist['退回在途-滞留']), n_pending_units, n_late_units, n_unreach_units))

# ============ 3. 附件01 召回批次售出订单清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '售出订单清单'
write_title(ws, '棉朵BloomBaby · 附件01 召回批次售出订单清单（%s批次%s，售出窗口2025-09-15~11-18，核验基准日%s）'
            % (SKU, BATCH, BASE_S), 11)
ws.append([])
hdr = ['序号', '订单号', '销售渠道', '客户ID', '商品名称', '批次号', '召回单价(元)', '购买件数',
       '下单日期', '签收日期', '订单状态']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i, (oid, ch, cust, qty, odate, _) in enumerate(ORDERS, 1):
    ws.append([i, oid, CH[ch], cust, SKU, BATCH, PRICE, qty, odate,
               res[oid]['ddate'], '已完成（已签收）'])
autowidth(ws, [7, 10, 10, 9, 14, 12, 12, 9, 12, 12, 15])
wrap_all(ws, ws.max_row - N_ORD + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('召回范围', '%s批次%s（生产日2025-08-14），经第三方检测印花部位可萃取重金属（铅）超标，%s监管备案并公告启动主动召回' % (SKU, BATCH, RECALL_S)),
    ('订单口径', '售出窗口2025-09-15~%s（召回启动即停售），共%d笔订单%d件，渠道分布=自营商城/天猫旗舰/京东旗舰各10单' % ('2025-11-18', N_ORD, N_UNIT)),
    ('核销基准', '核验基准日%s；召回单价%.0f元/件为原路退款口径（无券后价差异）' % (BASE_S, PRICE)),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_召回批次售出订单清单.xlsx')); print('att01 done')

# ============ 4. 附件02 客户通知触达记录 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '通知触达记录'
write_title(ws, '棉朵BloomBaby · 附件02 客户通知触达记录（召回启动%s，首波48h内27单+二波补全3单，基准日%s）'
            % (RECALL_S, BASE_S), 9)
ws.append([])
hdr = ['订单号', '通知波次', '首次通知日期', '短信触达', 'APP推送', '人工外呼', '触达结论',
       '触达天数(基准日)', '升级处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for oid, ch, cust, qty, odate, _ in ORDERS:
    w, nd, sms, app, call, concl = NOTIFY[oid]
    esc = '人工外呼排班+2025-12-03 EMS挂号信（回执销号）' if concl == '未触达' else '—'
    ws.append([oid, '第%d波' % w, nd, sms, app, call, concl, res[oid]['notify_days'], esc])
autowidth(ws, [10, 9, 13, 12, 10, 20, 10, 13, 40])
wrap_all(ws, ws.max_row - N_ORD + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('首波口径', '召回启动%s后48h内完成三通道首次触达共27单（短信+APP推送+人工外呼同步）' % RECALL_S),
    ('二波口径', 'RT-8023/8024/8025三单客户联系方式缺失，经支付渠道与收货地址补全后48h内完成首次触达（2025-11-29~12-02）'),
    ('触达判定', '任一通道确认（短信已读/APP已读/外呼接通确认）即"已触达"；三通道均失败="未触达"并按RC-07升级'),
    ('未触达处置', 'RT-8028短信停机+APP未注册+外呼无人接听；RT-8029短信未读+APP未读+外呼无人接听；均于12-03升级人工外呼排班与EMS挂号信'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_客户通知触达记录.xlsx')); print('att02 done')

# ============ 5. 附件03 退回物流在途明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '退回物流明细'
write_title(ws, '棉朵BloomBaby · 附件03 退回物流在途明细（免邮退回单已寄出%d单%d件，基准日%s）'
            % (n_ship_ord, n_ship_units, BASE_S), 9)
ws.append([])
hdr = ['订单号', '退回单号', '承运商', '寄出日期', '最近物流扫描', '物流状态',
       '到仓日期', '在途天数(基准日)', '在途判定']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for oid in _ship:
    rt = RET[oid]
    if rt['status'] == '退仓已签收':
        ws.append([oid, rt['label'], rt['carrier'], rt['ship'], rt['lscan'], rt['status'],
                   _recv[oid], res[oid]['transit_days'], '正常（%d天到仓）' % res[oid]['transit_days']])
    else:
        late = res[oid]['transit_now'] > TRANSIT_SLA
        ws.append([oid, rt['label'], rt['carrier'], rt['ship'], rt['lscan'], rt['status'],
                   '—', res[oid]['transit_now'],
                   '滞留异常（%d天>%d天）→工单LOG-1204' % (res[oid]['transit_now'], TRANSIT_SLA) if late
                   else '正常（%d天≤%d天）' % (res[oid]['transit_now'], TRANSIT_SLA)])
autowidth(ws, [10, 14, 11, 11, 13, 11, 11, 13, 36])
wrap_all(ws, ws.max_row - len(RET) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('寄回口径', '已触达且客户同意退回的订单由平台推送免邮退回单（顺丰/中通/圆通/京东物流），共22单29件；RT-8022在途9天无新扫描判定滞留异常'),
    ('在途天数', '到仓件=寄出至到仓自然天数；在途件=寄出至基准日%s天数；>%d天无新扫描即滞留异常' % (BASE_S, TRANSIT_SLA)),
    ('未寄回口径', '已触达待退回3单（RT-8023~8025）、逾期未退2单（RT-8026/8027）、未触达2单（RT-8028/8029）与验收回退1单（RT-8017）未产生退回物流'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_退回物流在途明细.xlsx')); print('att03 done')

# ============ 6. 附件04 退仓验收与退款流水 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '退仓验收明细'
write_title(ws, '棉朵BloomBaby · 附件04-表1 退仓验收明细（到仓%d单%d件，验收时限到仓48h内，基准日%s）'
            % (n_recv_ord, n_recv_units, BASE_S), 8)
ws.append([])
hdr = ['订单号', '到仓日期', '应退件数', '实收件数', '退回件批次号', '验收结论', '异常说明', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for oid in _recv:
    q = QC[oid]
    qty = res[oid]['qty']
    if q['qc'] == '合格':
        act = '进入退款流程'
    elif q['qc'] == '数量短缺':
        act = '按实收1件先行退款，短缺件物流核查（LOG-1201）'
    else:
        act = '原件退还客户（2025-12-01寄回），订单回退"待退回"'
    ws.append([oid, q['recv'], qty, q['recd_qty'], q['recd_batch'], q['qc'], q['note'], act])
autowidth(ws, [10, 11, 9, 9, 13, 10, 52, 40])
wrap_all(ws, ws.max_row - len(QC) + 1)

ws2 = wb.create_sheet('退款流水')
write_title(ws2, '附件04-表2 退款流水（验收合格/确认函后%d个工作日内原路退款，共%d笔%d件合计%.0f元）'
            % (REFUND_SLA, RF_TXN, RF_UNITS, RF_AMT), 8)
ws2.append([])
hdr2 = ['订单号', '退款件数', '召回单价(元)', '退款金额(元)', '退款日期', '退款流水号', '触发依据', 'SLA判定']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for r in RF:
    oid = r['oid']
    if oid == 'RT-8030':
        sla = '确认函后%d天退款，正常' % ((d(r['date']) - d(DISCARD[oid]['sign'])).days)
    else:
        delta = (d(r['date']) - d(QC[oid]['recv'])).days
        sla = '验收后%d天退款，正常' % delta if delta <= REFUND_SLA else '验收后%d天退款，超时1天已催办' % delta
    ws2.append([oid, r['units'], PRICE, r['amt'], r['date'], r['txn'], r['basis'], sla])
autowidth(ws2, [10, 9, 12, 11, 11, 14, 26, 26])
wrap_all(ws2, ws2.max_row - RF_TXN + 1)

ws3 = wb.create_sheet('自行处置确认')
write_title(ws3, '附件04-表3 自行处置确认函登记（客户确认召回件已自行处置→签署确认函→补偿退款闭环）', 5)
ws3.append([])
ws3.append(['订单号', '确认函编号', '签署日期', '客户确认内容', '核销口径']); style_header(ws3, ws3.max_row, 5)
ws3.append(['RT-8030', DISCARD['RT-8030']['doc'], DISCARD['RT-8030']['sign'],
            '客户确认商品已丢弃且不可找回，知晓召回原因并承诺不再转售/使用', '签署确认函+补偿退款完成即闭环'])
autowidth(ws3, [10, 30, 12, 60, 34]); wrap_all(ws3, 3)
wb.save(os.path.join(ATT, '附件04_退仓验收与退款流水.xlsx')); print('att04 done')

# ============ 7. 附件05 逆向物流核验规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则RC-01~08'
write_title(ws, '棉朵BloomBaby · 附件05 召回逆向物流核验规则（RC-01~08，本次闭环核验唯一判定依据）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容/判定公式', '结论/处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
    ['RC-01', '核验范围与环节', '对召回批次全部已售订单逐单核验4环节=通知触达/退回在途/退仓验收/退款核销；%d单×4环节=%d核验点，未到达环节记"未到环节"并留痕' % (N_ORD, N_ORD * 4), '全量留痕'],
    ['RC-02', '通知触达', '召回启动%s后48h内完成首波三通道（短信+APP推送+人工外呼）触达；联系方式缺失订单经渠道补全后48h内二波触达；任一通道确认="已触达"，三通道均失败="未触达"' % RECALL_S, '已触达/未触达'],
    ['RC-03', '退回在途', '已触达订单推送免邮退回单；寄出后基准日在途≤%d天且有正常扫描="在途正常"；>%d天无新扫描="滞留异常"→物流工单' % (TRANSIT_SLA, TRANSIT_SLA), '正常/滞留'],
    ['RC-04', '退仓验收', '到仓48h内验收：实收件数=订单件数且批次号=%s→"合格"；实收短缺→按实收先行退款+短缺件物流核查；批次不符→验收不通过、原件退还客户、订单回退"待退回"' % BATCH, '合格/短缺/不符'],
    ['RC-05', '退款核销', '验收合格或签署《自行处置确认函》后%d个工作日内，按实收合格件数×召回单价%.0f元原路退款；退款流水与订单一一对应；超时→催办登记' % (REFUND_SLA, PRICE), '核销'],
    ['RC-06', '逾期未退', '已触达未寄回，触达日至基准日>%d天→二次通知+10元补偿券激励；≤%d天为窗口内待退回' % (PENDING_SLA, PENDING_SLA), '二触+补偿券'],
    ['RC-07', '未触达处置', '三通道均失败→人工外呼排班+EMS挂号信（回执销号）；触达前订单保持"未闭环"，不得销号', '升级'],
    ['RC-08', '闭环判定', '订单闭环=①退仓验收合格且退款完成，或②客户签《自行处置确认函》且补偿退款完成；部分合格=部分闭环；批次不符回退=未闭环；核销校验：售出件数=已核销件数+未核销件数' % (), '闭环/未闭环'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [9, 16, 100, 16])
wrap_all(ws, ws.max_row - len(rules) + 1)
ws2 = wb.create_sheet('台账字段模板')
write_title(ws2, '附件05-表2 闭环核验台账字段模板（每订单×4环节逐项登记）', 4)
ws2.append([])
hdr2 = ['留痕字段', '字段说明', '示例', '必填']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for r in [
    ['环节', '通知/寄回/验收/退款四环节之一', '退仓验收', '是'],
    ['环节状态', '各环节判定词（已触达/在途正常/合格/已退款等）', '数量短缺', '是'],
    ['命中规则', 'RC-02~08编号', 'RC-04', '是'],
    ['证据来源', '附件编号+表名+行定位', '附件04表1 RT-8016行', '是'],
    ['异常/跟进', '工单号、二次通知、升级动作与日期', 'LOG-1201短缺件核查', '异常项必填'],
    ['复核人', '双人复核签字位', '专员A/组长B', '是'],
]:
    ws2.append(list(r))
autowidth(ws2, [14, 46, 30, 12])
wrap_all(ws2, 3)
wb.save(os.path.join(ATT, '附件05_逆向物流核验规则.xlsx')); print('att05 done')

# ============ 8. 交付物《召回商品逆向物流闭环核验台账.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '闭环核验总表'
write_title(ws, '棉朵BloomBaby · 召回商品逆向物流闭环核验台账 · Sheet1 闭环核验总表（%s批次%s，%d单%d件，基准日%s）'
            % (SKU, BATCH, N_ORD, N_UNIT, BASE_S), 10)
ws.append([])
hdr = ['序号', '订单号', '渠道', '客户ID', '件数', '通知环节', '寄回环节', '验收/退款环节',
       '闭环状态', '异常与跟进']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i, (oid, ch, cust, qty, odate, _) in enumerate(ORDERS, 1):
    r = res[oid]
    notify = '已触达%s' % r['ndate'] if r['reached'] else '未触达'
    if r['ret']:
        ship = '寄回%s（%s）' % (r['ret']['ship'], r['ret']['status'])
    else:
        ship = '未寄回'
    qc = r['qc']
    if qc:
        tail = '%s' % qc['qc'] + ('→退款%s元' % int(r['refund']['amt']) if r['refund'] else '→原件退还')
    elif r['oid'] in DISCARD:
        tail = '确认函→退款%s元' % int(r['refund']['amt'])
    else:
        tail = '未到环节'
    ws.append([i, oid, CH[ch], cust, qty, notify, ship, tail, r['state'], r['state_txt']])
autowidth(ws, [7, 10, 9, 9, 7, 16, 26, 24, 14, 56])
wrap_all(ws, ws.max_row - N_ORD + 1)

ws2 = wb.create_sheet('通知触达核验')
write_title(ws2, '核验台账 · Sheet2 通知触达核验（RC-02/07：首波27单48h+二波补全3单，触达%d/未触达%d）' % (N_REACH, N_UNREACH), 8)
ws2.append([])
hdr2 = ['订单号', '波次', '首次通知日期', '短信/APP/外呼', '触达结论', 'SLA判定', '触达天数', '升级处置']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for oid, ch, cust, qty, odate, _ in ORDERS:
    w, nd, sms, app, call, concl = NOTIFY[oid]
    sla = '首波48h内' if w == 1 else '补全后48h内'
    esc = '外呼排班+12-03挂号信' if concl == '未触达' else '—'
    ws2.append([oid, '第%d波' % w, nd, '%s/%s/%s' % (sms, app, call), concl, sla,
                res[oid]['notify_days'], esc])
autowidth(ws2, [10, 9, 13, 34, 10, 13, 10, 24])
wrap_all(ws2, ws2.max_row - N_ORD + 1)

ws3 = wb.create_sheet('寄回与验收核验')
write_title(ws3, '核验台账 · Sheet3 寄回与退仓验收核验（RC-03/04：寄回%d单，到仓%d单，在途判定+验收结论）' % (n_ship_ord, n_recv_ord), 9)
ws3.append([])
hdr3 = ['订单号', '应退件数', '寄出日期', '承运商', '物流状态', '在途判定', '到仓日期', '验收结论', '处置']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for oid in _ship:
    r = res[oid]; rt = r['ret']; q = r['qc']
    if rt['status'] == '退仓已签收':
        transit_j = '正常（%d天）' % r['transit_days']
        recv_s, qc_s = q['recv'], q['qc']
        act = {'合格': '进入退款', '数量短缺': '按实收退款+LOG-1201', '批次不符': '原件退还+回退待退'}[qc_s]
    else:
        recv_s, qc_s, act = '—', '未到仓', ('工单LOG-1204' if rt['status'] == '在途滞留' else '继续跟踪')
        transit_j = r['state_txt'].split('→')[0]
    ws3.append([oid, r['qty'], rt['ship'], rt['carrier'], rt['status'], transit_j, recv_s, qc_s, act])
for oid in [o[0] for o in ORDERS if o[0] not in _ship and res[o[0]]['reached']]:
    r = res[oid]
    ws3.append([oid, r['qty'], '—', '—', '未寄回', '—', '—', '未到环节', r['state_txt']])
autowidth(ws3, [10, 9, 11, 11, 11, 30, 11, 10, 40])
wrap_all(ws3, 3)

ws4 = wb.create_sheet('退款核销明细')
write_title(ws4, '核验台账 · Sheet4 退款核销明细（RC-05/08：%d笔%d件%.0f元；核销校验 售出%d=已核销%d+未核销%d）'
            % (RF_TXN, RF_UNITS, RF_AMT, N_UNIT, n_recon_units, n_open_units), 7)
ws4.append([])
hdr4 = ['订单号', '退款件数', '退款金额(元)', '退款日期', '流水号', '触发依据', 'SLA判定']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
for r in RF:
    oid = r['oid']
    delta = ((d(r['date']) - d(DISCARD[oid]['sign'])).days if oid == 'RT-8030'
             else (d(r['date']) - d(QC[oid]['recv'])).days)
    sla = '超时1天已催办' if res[oid].get('refund_late') else '正常（%d天）' % delta
    ws4.append([oid, r['units'], r['amt'], r['date'], r['txn'], r['basis'], sla])
autowidth(ws4, [10, 9, 12, 11, 14, 28, 16])
wrap_all(ws4, ws4.max_row - RF_TXN + 1)
ws4b = wb.create_sheet('未核销明细')
write_title(ws4b, '核验台账 · Sheet4b 未核销件明细（未核销%d件=在途%d+待退%d+逾期%d+未触达%d+异常在办2）'
            % (n_open_units, n_transit_units, n_pending_units, n_late_units, n_unreach_units), 6)
ws4b.append([])
hdr4b = ['订单号', '未核销件数', '环节', '状态', '跟进动作', '责任方']
ws4b.append(hdr4b); style_header(ws4b, ws4b.max_row, len(hdr4b))
for oid, ch, cust, qty, odate, _ in ORDERS:
    r = res[oid]
    if r['state'] == '闭环':
        continue
    if r['state'] == '部分闭环':
        n, stage = 1, '退仓验收'
    elif r['state'] == '验收异常-回退待退':
        n, stage = r['qty'], '待退回(回退)'
    elif r['state'].startswith('退回在途'):
        n, stage = r['qty'], '退回在途'
    elif r['state'] == '已通知待退回':
        n, stage = r['qty'], '待退回'
    elif r['state'] == '逾期未退':
        n, stage = r['qty'], '逾期未退'
    else:
        n, stage = r['qty'], '未触达'
    owner = '物流' if stage in ('退回在途', '退仓验收') else ('客服' if stage in ('逾期未退', '未触达') else '客服+物流')
    ws4b.append([oid, n, stage, r['state'], r['state_txt'], owner])
autowidth(ws4b, [10, 11, 12, 16, 56, 12])
wrap_all(ws4b, 3)

ws5 = wb.create_sheet('统计汇总与口径')
write_title(ws5, '核验台账 · Sheet5 统计汇总与口径（基准日%s，规则RC-01~08）' % BASE_S, 3)
ws5.append([])
ws5.append(['指标', '数值/判定', '口径说明']); style_header(ws5, ws5.max_row, 3)
rows5 = [
    ('核验对象', '召回批次%s售出%d单%d件×4环节=%d核验点' % (BATCH, N_ORD, N_UNIT, N_ORD * 4), 'RC-01'),
    ('通知触达', '首波27单48h内+二波补全3单；已触达%d单/未触达%d单（触达率%.1f%%）' % (N_REACH, N_UNREACH, N_REACH / N_ORD * 100), 'RC-02/07'),
    ('寄回情况', '已寄回%d单%d件（占售出件数%.1f%%）' % (n_ship_ord, n_ship_units, n_ship_units / N_UNIT * 100), 'RC-03'),
    ('到仓验收', '到仓%d单%d件：合格21件（含短缺单实收1件）/批次不符拒收1件/在途未到6件' % (n_recv_ord, n_recv_units), 'RC-04'),
    ('退款核销', '退款%d笔%d件合计%.0f元（%d件×%.0f元）；超时1笔（RT-8007第4天）已催办' % (RF_TXN, RF_UNITS, RF_AMT, RF_UNITS, PRICE), 'RC-05'),
    ('闭环判定', '闭环16单（退仓15+确认函1）/部分闭环1/回退待退1/在途5/待退3/逾期2/未触达2=30单', 'RC-08'),
    ('核销校验', '售出%d件=已核销%d件+未核销%d件（在途6+待退4+逾期3+未触达3+异常2）' % (N_UNIT, n_recon_units, n_open_units), 'RC-08 恒等式'),
    ('渠道分布', '自营商城/天猫旗舰/京东旗舰各10单', '附件01'),
    ('异常事项', '8项：短缺1/错批1/在途滞留1/逾期2/未触达2/退款超时1', '逐项留痕'),
]
for r in rows5:
    ws5.append(list(r))
autowidth(ws5, [14, 84, 18])
wrap_all(ws5, 3)

ws6 = wb.create_sheet('异常与跟进清单')
write_title(ws6, '核验台账 · Sheet6 异常与跟进清单（8项，按环节排序）', 6)
ws6.append([])
hdr6 = ['订单号', '环节', '异常/跟进事项', '处置动作', '时限/工单', '当前状态']
ws6.append(hdr6); style_header(ws6, ws6.max_row, len(hdr6))
issues = [
    ('RT-8016', '退仓验收', '应退2件实收1件', '短缺1件物流核查', 'LOG-1201', '在办'),
    ('RT-8017', '退仓验收', '退回件批次BP-2025-05非召回批次', '原件退还客户+订单回退待退回', '2025-12-01退还', '在办'),
    ('RT-8022', '退回在途', '在途9天无新扫描（滞留武汉转运中心）', '物流异常工单+承运商催派', 'LOG-1204', '在办'),
    ('RT-8026', '待退回', '触达后16天未寄回（>14天）', '12-04二次通知+10元补偿券', '二次触达已发', '在办'),
    ('RT-8027', '待退回', '触达后15天未寄回（>14天）', '12-04二次通知+10元补偿券', '二次触达已发', '在办'),
    ('RT-8028', '通知触达', '短信停机+APP未注册+外呼无人接听', '人工外呼排班+EMS挂号信', '12-03寄出回执销号', '在办'),
    ('RT-8029', '通知触达', '短信未读+APP未读+外呼无人接听', '人工外呼排班+EMS挂号信', '12-03寄出回执销号', '在办'),
    ('RT-8007', '退款核销', '验收后第4天退款（SLA 3天）', '催办登记+客户致歉', 'RF-2025-1207', '已办结'),
]
for r in issues:
    ws6.append(list(r))
autowidth(ws6, [10, 11, 44, 34, 20, 9])
wrap_all(ws6, ws6.max_row - len(issues) + 1)
wb.save(os.path.join(DEL, '召回商品逆向物流闭环核验台账.xlsx')); print('deliverable done')

# ============ 9. stats.json（关键数字自洽证据） ============
stats = dict(
    base_date=BASE_S, recall_start=RECALL_S, sku=SKU, batch=BATCH, price=PRICE,
    orders=N_ORD, units=N_UNIT, check_points=N_ORD * 4,
    channels={'自营商城': 10, '天猫旗舰': 10, '京东旗舰': 10},
    notify=dict(wave1=27, wave2=3, reached=N_REACH, unreachable=N_UNREACH,
                reach_rate=round(N_REACH / N_ORD * 100, 1)),
    ship=dict(orders=n_ship_ord, units=n_ship_units),
    recv=dict(orders=n_recv_ord, units=n_recv_units, qc_pass_units=n_qc_pass_units,
              reject=1, shortage_discrepancy=1),
    refund=dict(txns=RF_TXN, units=RF_UNITS, amount=RF_AMT, late=1, sla_days=REFUND_SLA),
    transit=dict(orders=n_transit_ord, units=n_transit_units, overdue=['RT-8022']),
    pending=dict(in_window=dist['已通知待退回'], overdue=dist['逾期未退'],
                 sla_days=PENDING_SLA),
    unreachable=dist['未触达'],
    discarded=['RT-8030'],
    closed_orders=dist['闭环'], partial=dist['部分闭环'], rejected_open=dist['验收异常-回退待退'],
    recon=dict(sold=N_UNIT, settled=n_recon_units, open_=n_open_units,
               open_detail=dict(transit=n_transit_units, pending=n_pending_units,
                                overdue=n_late_units, unreachable=n_unreach_units,
                                exception=2)),
    state_dist={s: dist[s] for s in STATE_BUCKETS},
    issues=[dict(oid=r[0], stage=r[1], item=r[2], action=r[3], ticket=r[4], status=r[5]) for r in issues],
    per_order={o[0]: dict(qty=o[3], bucket=o[5], notify=NOTIFY[o[0]][1], state=res[o[0]]['state'],
                          refund=res[o[0]]['refund']['amt'] if res[o[0]]['refund'] else 0) for o in ORDERS},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
