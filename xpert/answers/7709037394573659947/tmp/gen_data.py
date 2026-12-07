#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037394573659947 核验商品在途订单（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby订单履约部在途订单核验——下架决定DL-2025-1105-01（硅胶牙胶TG-01批次G-2510
#   小部件拉力不合格一级质量事件，关联TG-02/BT-240同产线同配件批次），下架生效时点T0=2025-11-05 08:00。
#   候选订单47单→在池43单（4单非受影响SKU排除）→三态分流：
#   A已付款未发货拦截15 / B已发货在途召退17 / C已签收正常交付11（+召退失败转登记1=台账12）。
# 处置依据附件01 DL-TR-01~08：分流时点/三态定义/拦截口径/召退口径/台账口径/混合订单/金额口径/时限复核。
# 自包含：SKU/订单台账/物流凭证/承运商能力全部内联；样式复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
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

T0 = dt.datetime(2025, 11, 5, 8, 0)          # 下架生效时点
BASE = '2025-11-05 08:00'

def T(s):
    return dt.datetime.strptime('2025-' + s, '%Y-%m-%d %H:%M') if s else None

# ============================================================
# SKU主数据：受影响3个（下架决定DL-2025-1105-01）+ 未受影响2个（混合/排除对照）
# ============================================================
SKU = {
 'TG-01':  ('棉朵硅胶磨牙牙胶',          49.00,  '批次G-2510（涉事批次）',       '受影响-下架'),
 'TG-02':  ('棉朵液态硅胶安抚奶嘴2只装',  69.00,  '批次P-2511（同产线关联）',     '受影响-下架'),
 'BT-240': ('棉朵PPSU宽口奶瓶240ml',     119.00, '批次N-0908（共用硅胶奶嘴配件）', '受影响-下架'),
 'BB-ROMP':('棉朵婴儿连体哈衣',          129.00, '常规在售',                     '未受影响'),
 'BB-BIB': ('棉朵纯棉围嘴3条装',          39.00,  '常规在售',                     '未受影响'),
}
AFF = {k for k, v in SKU.items() if v[3] == '受影响-下架'}

# ============================================================
# 候选订单主台账 47单
# (oid, 渠道, 下单时间, 付款时间, 付款方式, 实付金额, 首扫揽收, T0时点物流节点,
#  POD签收时间, 承运商, 订单行[(sku,qty)], 备注)
# ============================================================
O = [
 # ---------- A类：已付款未发货（未拣货/拣货中/已拣未发/面单已打未揽收） ----------
 ('OID-A01','自营App',  '11-04 09:12','11-04 09:15','全额', None,None,'—',None,'—',[('TG-01',2)],'待发货·未拣货'),
 ('OID-A02','天猫旗舰', '11-04 21:40','11-04 21:43','全额', None,None,'—',None,'—',[('TG-02',1)],'待发货·拣货中'),
 ('OID-A03','京东自营', '11-04 15:05','11-04 15:08','全额', None,None,'—',None,'—',[('BT-240',1)],'待发货·已拣未发'),
 ('OID-A04','抖音小店', '11-05 01:30','11-05 01:32','全额', None,None,'—',None,'—',[('TG-01',4)],'待发货·未拣货'),
 ('OID-A05','自营App',  '11-03 20:11','11-03 20:15','全额', None,None,'—',None,'—',[('BT-240',1)],'待发货·已拣未发'),
 ('OID-A06','天猫旗舰', '11-04 18:26','11-04 18:29','全额', None,None,'—',None,'—',[('TG-01',3)],'待发货·未拣货'),
 ('OID-A07','京东自营', '11-04 23:55','11-04 23:58','全额', None,None,'—',None,'—',[('TG-02',2)],'待发货·拣货中'),
 ('OID-A08','抖音小店', '11-05 06:02','11-05 06:05','全额', None,None,'—',None,'—',[('TG-01',1)],'待发货·未拣货'),
 ('OID-A09','自营App',  '11-04 12:00','11-04 12:03','全额', None,None,'—',None,'—',[('BT-240',1),('TG-01',1)],'待发货·已拣未发'),
 ('OID-A10','天猫旗舰', '11-04 08:47','11-04 08:50','全额', None,None,'—',None,'—',[('TG-02',2)],'待发货·未拣货'),
 ('OID-A11','天猫旗舰', '11-04 19:33','11-04 19:36','全额', None,None,'—',None,'—',[('TG-01',1),('BB-ROMP',1)],'混合订单·拣货中→拆单部分退'),
 ('OID-A12','京东自营', '11-04 10:15','11-04 10:18','全额', None,None,'—',None,'—',[('TG-02',1),('BB-BIB',2)],'混合订单·未拣货→拆单部分退'),
 ('OID-A13','自营App',  '11-03 14:00','11-03 14:05','订金', 20.00,None,'—',None,'—',[('BT-240',1)],'预售订金单（尾款11-20开付）→退订金'),
 ('OID-A14','京东自营', '11-04 22:08','11-04 22:11','全额', None,None,'—',None,'顺丰',[('TG-01',2)],'面单已打（11-05 06:40生成）未揽收→按未发货归A'),
 ('OID-A15','自营App',  '11-04 16:20',None,          '货到付款',0.00,None,'—',None,'—',[('TG-02',1)],'货到付款未付款→取消零退款'),
 # ---------- B类：已发货在途未签收（首扫揽收<T0，无POD） ----------
 ('OID-B01','天猫旗舰', '11-03 11:20','11-03 11:25','全额', None,'11-04 10:00','干线运输中',None,'中通',[('TG-01',2)],'干线在途→召退'),
 ('OID-B02','京东自营', '11-03 15:44','11-03 15:47','全额', None,'11-04 08:30','干线运输中',None,'京东物流',[('BT-240',1)],'干线在途→召退'),
 ('OID-B03','抖音小店', '11-04 09:00','11-04 09:04','全额', None,'11-04 18:00','干线运输中',None,'中通',[('TG-02',3)],'干线在途→召退'),
 ('OID-B04','自营App',  '11-04 13:30','11-04 13:34','全额', None,'11-05 05:00','干线运输中',None,'顺丰',[('TG-01',1)],'干线在途→召退'),
 ('OID-B05','天猫旗舰', '11-04 20:15','11-04 20:19','全额', None,'11-05 03:10','干线运输中',None,'圆通',[('BT-240',1),('TG-02',1)],'干线在途→召退'),
 ('OID-B06','京东自营', '11-04 23:00','11-04 23:04','全额', None,'11-05 06:20','干线运输中',None,'京东物流',[('TG-01',1),('BB-BIB',1)],'混合订单·整单召退后未受影响行重发'),
 ('OID-B07','抖音小店', '11-05 00:40','11-05 00:44','全额', None,'11-05 06:50','干线运输中',None,'韵达',[('TG-02',1)],'干线在途→召退'),
 ('OID-B08','自营App',  '11-04 16:44','11-04 16:48','全额', None,'11-04 23:00','干线运输中',None,'顺丰',[('TG-01',2)],'干线在途→召退'),
 ('OID-B09','天猫旗舰', '11-02 10:00','11-02 10:05','全额', None,'11-03 09:00','派送中',None,'中通',[('TG-02',1)],'派送中→高优先召退'),
 ('OID-B10','京东自营', '11-02 21:30','11-02 21:34','全额', None,'11-03 14:00','派送中',None,'京东物流',[('BT-240',1)],'派送中→高优先召退'),
 ('OID-B11','抖音小店', '11-03 08:25','11-03 08:29','全额', None,'11-03 20:00','派送中',None,'韵达',[('TG-01',2)],'派送中→高优先召退'),
 ('OID-B12','自营App',  '11-02 19:00','11-02 19:04','全额', None,'11-03 10:30','派送中', '11-05 09:12','顺丰',[('TG-01',1)],'召退指令下发前已签收→拦截失败转C台账+召回通知'),
 ('OID-B13','天猫旗舰', '11-02 15:20','11-02 15:24','全额', None,'11-03 11:00','驿站待取',None,'中通',[('TG-01',1),('TG-02',1)],'11-04 18:00入柜待取→驿站取回'),
 ('OID-B14','抖音小店', '11-03 22:10','11-03 22:14','全额', None,'11-04 09:40','驿站待取',None,'中通',[('TG-02',1)],'驿站待取→取回'),
 ('OID-B15','Amazon-US','11-03 03:00','11-03 03:06','全额', None,'11-03 22:00','出口清关中',None,'燕文物流',[('BT-240',2)],'跨境在途·不可拦截→指引客户拒收退运'),
 ('OID-B16','Amazon-US','11-04 05:30','11-04 05:36','全额', None,'11-04 20:00','国际干线',None,'云途物流',[('TG-02',2)],'跨境在途·不可拦截→指引客户拒收退运'),
 ('OID-B17','Amazon-US','11-04 14:00','11-04 14:06','全额', None,'11-05 02:00','出口清关中',None,'燕文物流',[('TG-01',3)],'跨境在途·不可拦截→指引客户拒收退运'),
 # ---------- C类：已签收（POD≤T0）正常交付台账 ----------
 ('OID-C01','天猫旗舰', '10-30 12:00','10-30 12:04','全额', None,'10-31 08:00','已签收','11-01 10:20','中通',[('TG-02',1)],'正常交付·登记台账'),
 ('OID-C02','京东自营', '10-30 16:30','10-30 16:34','全额', None,'10-31 09:30','已签收','11-01 16:45','京东物流',[('BT-240',1)],'正常交付·登记台账'),
 ('OID-C03','自营App',  '10-31 08:00','10-31 08:05','全额', None,'10-31 20:00','已签收','11-02 09:30','顺丰',[('TG-01',2)],'正常交付·登记台账'),
 ('OID-C04','抖音小店', '11-01 10:20','11-01 10:24','全额', None,'11-01 22:00','已签收','11-02 20:10','中通',[('TG-02',2)],'正常交付·登记台账'),
 ('OID-C05','天猫旗舰', '11-01 14:00','11-01 14:05','全额', None,'11-02 09:00','已签收','11-03 11:35','圆通',[('TG-01',1)],'正常交付·登记台账'),
 ('OID-C06','京东自营', '11-01 18:00','11-01 18:05','全额', None,'11-02 10:00','已签收','11-03 18:20','京东物流',[('BT-240',1),('BB-BIB',1)],'混合订单·正常交付（受影响行登记）'),
 ('OID-C07','自营App',  '11-02 09:30','11-02 09:34','全额', None,'11-02 21:00','已签收','11-04 09:15','顺丰',[('TG-02',1)],'正常交付·登记台账'),
 ('OID-C08','抖音小店', '11-02 14:00','11-02 14:05','全额', None,'11-03 08:30','已签收','11-04 14:50','韵达',[('TG-01',3)],'正常交付·登记台账'),
 ('OID-C09','天猫旗舰', '11-02 20:40','11-02 20:45','全额', None,'11-03 15:00','已签收','11-04 19:05','中通',[('BT-240',1)],'正常交付·登记台账'),
 ('OID-C10','Amazon-US','10-28 09:00','10-28 09:06','全额', None,'10-29 02:00','已签收','11-04 08:30','燕文物流',[('TG-01',2)],'跨境正常交付·登记台账'),
 ('OID-C11','京东自营', '11-01 18:30','11-01 18:35','全额', None,'11-02 19:00','运输中(快照滞后)','11-04 21:40','京东物流',[('TG-02',1)],'快照仍显示运输中，POD凭证11-04 21:40≤T0→按已签收归C'),
 # ---------- 范围外：不含受影响SKU（核验排除） ----------
 ('OID-X01','天猫旗舰', '11-04 10:00','11-04 10:05','全额', None,'11-04 20:00','干线运输中',None,'中通',[('BB-ROMP',1)],'无受影响SKU→排除'),
 ('OID-X02','自营App',  '11-04 11:30','11-04 11:34','全额', None,None,'—',None,'—',[('BB-BIB',2)],'无受影响SKU→排除'),
 ('OID-X03','京东自营', '11-03 09:00','11-03 09:04','全额', None,'11-04 10:00','干线运输中',None,'京东物流',[('BB-ROMP',1),('BB-BIB',1)],'无受影响SKU→排除'),
 ('OID-X04','抖音小店', '11-04 22:00','11-04 22:05','全额', None,None,'—',None,'—',[('BB-BIB',3)],'无受影响SKU→排除'),
]

# ---------- 分流引擎 ----------
def aff_amt(lines):
    return round(sum(SKU[s][1] * q for s, q in lines if s in AFF), 2)

def total_amt(lines):
    return round(sum(SKU[s][1] * q for s, q in lines), 2)

def classify(o):
    """返回 (大类, 子动作)；oid末位记录分流标签"""
    oid, ch, ot, pt, pk, paid, ship, node, sign, carr, lines, note = o
    sign_t, ship_t = T(sign), T(ship)
    if sign_t and sign_t <= T0:
        return 'C', '已签收·正常交付台账'
    if ship_t and ship_t < T0:
        if oid == 'OID-B12':
            return 'B', '召退失败·已签收转C台账+召回通知'
        if node in ('出口清关中', '国际干线'):
            return 'B', '跨境在途不可拦截·拒收退运指引'
        if node == '派送中':
            return 'B', '派送中召退（高优先）'
        if node == '驿站待取':
            return 'B', '驿站待收取回'
        return 'B', '干线召退'
    return 'A', {'订金': '拦截取消·退订金', '货到付款': '拦截取消·零退款'}.get(pk, '拦截取消·全额退款')

rows = []
for o in O:
    oid, ch, ot, pt, pk, paid, ship, node, sign, carr, lines, note = o
    in_scope = any(s in AFF for s, _ in lines)
    a_amt = aff_amt(lines)
    cls, act = ('范围外', '排除') if not in_scope else classify(o)
    if cls == 'A':
        refund = 0.0 if pk == '货到付款' else (paid if pk == '订金' else a_amt)
    elif cls == 'B':
        refund = 0.0 if '失败' in act else a_amt       # 拟退款（退回入库/拒收退运后执行）
    elif cls == 'C':
        refund = 0.0                                  # 正常交付不退款
    else:
        refund = 0.0
    rows.append(dict(oid=oid, ch=ch, ot='2025-' + ot, pt='2025-' + pt if pt else '—',
                     pk=pk, paid=round(paid, 2) if paid is not None else total_amt(lines),
                     ship='2025-' + ship if ship else '—', node=node,
                     sign='2025-' + sign if sign else '—', carr=carr,
                     lines='; '.join('%s×%d' % (s, q) for s, q in lines),
                     amt=total_amt(lines), a_amt=a_amt, in_scope=in_scope,
                     cls=cls, act=act, refund=round(refund, 2), note=note))

pool = [r for r in rows if r['in_scope']]
A = [r for r in pool if r['cls'] == 'A']
B = [r for r in pool if r['cls'] == 'B']
C = [r for r in pool if r['cls'] == 'C']
B12 = next(r for r in B if r['oid'] == 'OID-B12')
B_ok = [r for r in B if r['oid'] != 'OID-B12']
C_ledger = C + [B12]                                   # 已交付台账=正常交付+召退失败签收
X = [r for r in rows if not r['in_scope']]

n_all, n_pool = len(rows), len(pool)
sumA = round(sum(r['refund'] for r in A), 2)
sumB_all = round(sum(r['a_amt'] for r in B), 2)
sumB_ok = round(sum(r['a_amt'] for r in B_ok), 2)
sumB_cross = round(sum(r['a_amt'] for r in B if '跨境' in r['act']), 2)
sumC = round(sum(r['a_amt'] for r in C), 2)
sumC_ledger = round(sum(r['a_amt'] for r in C_ledger), 2)
gmv = round(sum(r['a_amt'] for r in pool), 2)
units_aff = {s: sum(q for r in pool for ss, q in [(l.split('×')[0], int(l.split('×')[1])) for l in r['lines'].split('; ')] if ss == s) for s in AFF}
mixed = [r['oid'] for r in pool if len(r['lines'].split('; ')) > 1 and r['a_amt'] < r['amt']]
recall_cost = round(8 * sum(1 for r in B_ok if '跨境' not in r['act']) + 45 * sum(1 for r in B if '跨境' in r['act']), 2)
sumA_amt = round(sum(r['a_amt'] for r in A), 2)          # A类受影响行金额（含COD未付款行/预售行货值）

print('候选%d 在池%d 排除%d | A%d B%d C%d' % (n_all, n_pool, len(X), len(A), len(B), len(C)))
print('A退款¥%.2f B受影响金额¥%.2f(在途拟退¥%.2f 其中跨境¥%.2f) C台账¥%.2f(+%s=¥%.2f) GMV¥%.2f'
      % (sumA, sumB_all, sumB_ok, sumB_cross, sumC, B12['oid'], sumC_ledger, gmv))
print('受影响件数', units_aff, '混合单', mixed, '召退成本¥%.2f' % recall_cost)

# ============================================================
# 附件01 在途订单分流规则（DL-TR-01~08）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分流规则'
write_title(ws, '棉朵BloomBaby · 附件01 下架决定在途订单分流规则（DL-TR-01~08，下架生效时点T0=%s）' % BASE, 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定/处置口径', '处置输出']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
 ['DL-TR-01', '分流时点与对象口径', '分流时点T0=下架决定生效时点2025-11-05 08:00；核验对象=订单中含任一受影响SKU（TG-01/TG-02/BT-240，见附件02）的订单47单候选中43单；不含受影响SKU的订单4单直接排除留痕；以T0时点履约+物流状态分流，不下单不追溯T0后新订单', '在池订单清单+排除留痕'],
 ['DL-TR-02', '三态定义', 'A已付款未发货：承运商首扫揽收前（未拣货/拣货中/已拣未发/已打面单未揽收）；B已发货在途：首扫揽收<T0且无POD签收（含干线/派送中/驿站待取/出口清关/国际干线）；C已签收：POD签收时间≤T0（物流快照滞后时以签收凭证为准）', '逐单三态判定'],
 ['DL-TR-03', 'A类拦截口径', 'T0+2h内WMS冻结拣货发货并取消订单；已付款单原路全额退款（退款=受影响SKU行实付金额，24h内退款受理）；货到付款单直接取消零退款；预售订金单退已付订金（尾款不开付）', '拦截指令+退款受理单'],
 ['DL-TR-04', 'B类召退口径', 'T0+2h内向承运商下发召退指令：干线/派送中/驿站待取→拦截退回（派送中与驿站优先）；出口清关/国际干线→承运商不可拦截→客服24h内指引客户拒收退运；退回入库质检后执行退款（=受影响SKU行实付金额）；召退指令发出前已签收→拦截失败转C台账并登记售后召回通知', '召退指令+拒收指引+失败转办'],
 ['DL-TR-05', 'C类台账口径', '已签收订单正常交付不拦截，逐单登记签收凭证入已交付台账；本事件属质量安全下架→全部转售后召回客户通知流程（台账登记交接，不含通知执行本身）', '已交付台账+召回通知转办'],
 ['DL-TR-06', '混合订单口径', '含受影响+未受影响SKU：A类拆单——受影响行拦截退款、未受影响行正常履约，运费归属履约部分不退；B类整单召退回仓——未受影响SKU回仓后重发或按客户意愿处理，退款仅计受影响行；C类正常交付，受影响行登记台账', '拆单/重发记录'],
 ['DL-TR-07', '金额口径', '退款基数=受影响SKU行实付金额（实付已为券后口径，平台券退券不退现金不重复计）；召退逆向物流费由公司承担计入质量成本：国内召退¥8/单、跨境拒收退运¥45/单；已交付台账仅登记金额不产生退款', '退款测算表+费用测算'],
 ['DL-TR-08', '时限与复核口径', 'T0+2h完成全部拦截/召退指令下发并留指令号；T0+24h输出首轮核验报告；逐单留痕（状态+判定依据+处置指令）；快照与POD冲突、承运商拒退、金额争议→升级品质与合规联合工作组复核', '核验报告+复核清单'],
]:
    ws.append(r)
autowidth(ws, [11, 20, 96, 26]); wrap_all(ws, 4)

ws2 = wb.create_sheet('三态定义速查')
ws2.append(['分流', 'T0时点判定条件', '处置方向']); style_header(ws2, 1, 3)
for a, b, c in [
 ['A 已付款未发货', '无承运商首扫揽收记录（未拣货/拣货中/已拣未发/已打面单未揽收）；货到付款单视同未付款一并拦截', 'WMS冻结+取消+原路退款（货到付款零退款）'],
 ['B 已发货在途', '首扫揽收<T0且无POD签收：干线/派送中/驿站待取→可拦截召退；出口清关/国际干线→不可拦截', '承运商召退或拒收退运指引'],
 ['C 已签收', 'POD签收时间≤T0（快照滞后以POD为准）；召退指令发出前签收同口径', '正常交付台账+安全事件转召回通知'],
]:
    ws2.append([a, b, c])
autowidth(ws2, [16, 72, 44]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_在途订单分流规则.xlsx')); print('att01 done')

# ============================================================
# 附件02 下架决定与影响SKU清单
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '下架决定'
write_title(ws, '棉朵BloomBaby · 附件02 下架决定DL-2025-1105-01与影响SKU清单', 4)
ws.append([])
ws.append(['项目', '内容', '', '']); style_header(ws, ws.max_row, 4)
for a, b in [
 ('决定编号', 'DL-2025-1105-01'),
 ('事件定性', '一级质量事件QE-2025-1103-02：TG-01硅胶磨牙牙胶批次G-2510咬头部件拉力抽检不合格（小部件脱落误吞风险），品质与合规联合工作组判定全渠道紧急下架'),
 ('生效时点T0', '2025-11-05 08:00（全渠道统一）'),
 ('影响SKU', 'TG-01（批次G-2510，涉事批次）；TG-02（批次P-2511，同产线关联）；BT-240（批次N-0908，共用硅胶奶嘴配件）'),
 ('核验任务', '订单履约部按DL-TR-01~08对T0时点未闭环+已签收订单做三态分流核验，T0+24h输出核验报告'),
 ('不受影响对照', 'BB-ROMP连体哈衣、BB-BIB围嘴等非硅胶小部件品类不在本决定范围（见SKU对照表）'),
]:
    ws.append([a, b, '', ''])
autowidth(ws, [14, 104, 4, 4]); wrap_all(ws, 4)

ws2 = wb.create_sheet('SKU对照表')
ws2.append(['SKU', '品名', '实付单价(¥)', '批次/关联说明', '判定']); style_header(ws2, 1, 5)
for k, v in SKU.items():
    ws2.append([k, v[0], v[1], v[2], v[3]])
autowidth(ws2, [10, 28, 12, 34, 14]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_下架决定与影响SKU清单.xlsx')); print('att02 done')

# ============================================================
# 附件03 候选订单主台账（47单）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '候选订单台账'
write_title(ws, '棉朵BloomBaby · 附件03 候选订单主台账（T0=%s时点订单池47单，OMS+TMS快照）' % BASE, 12)
ws.append([])
hdr = ['订单号', '渠道', '下单时间', '付款时间', '付款方式', '实付金额(¥)', '首扫揽收', 'T0时点物流节点', 'POD签收时间', '承运商', '订单行SKU×数量', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in rows:
    ws.append([r['oid'], r['ch'], r['ot'], r['pt'], r['pk'], r['paid'], r['ship'], r['node'], r['sign'], r['carr'], r['lines'], r['note']])
autowidth(ws, [10, 10, 14, 14, 9, 11, 14, 15, 14, 10, 30, 46]); wrap_all(ws, 4)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('台账口径', 'T0=2025-11-05 08:00时点订单池快照47单（OID-A/B/C/X系列）；X系列4单不含受影响SKU，仅作核验排除对照'),
 ('付款口径', '全额=已全额付款（金额为券后实付）；订金=预售仅付订金；货到付款=未付款'),
 ('物流口径', '首扫揽收=承运商首次揽收扫描时间；T0时点物流节点=快照状态；POD签收时间=签收凭证时间，OID-C11快照滞后为典型冲突样本'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_候选订单主台账.xlsx')); print('att03 done')

# ============================================================
# 附件04 物流轨迹与签收凭证（29单：B17+C11+A14面单未揽收）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '物流轨迹台账'
write_title(ws, '棉朵BloomBaby · 附件04 物流轨迹与签收凭证（已打面单/已揽收29单，T0=%s快照）' % BASE, 9)
ws.append([])
hdr = ['订单号', '运单号', '承运商', '首扫揽收时间', 'T0时点节点', '最近轨迹（T0时点）', 'POD签收时间', '凭证', '核验要点']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
tn = {'顺丰': 'SF', '京东物流': 'JD', '中通': 'ZTO', '圆通': 'YTO', '韵达': 'YD', '燕文物流': 'YW', '云途物流': 'YT'}
traj = {'干线运输中': '已离开发货城市分拨中心，干线运输中', '派送中': '到达目的地网点，快递员派送中',
        '驿站待取': '已入菜鸟驿站/自提柜，待取件', '出口清关中': '出口报关查验中（口岸）',
        '国际干线': '已上国际航班/干线段', '已签收': '已签收（POD）', '运输中(快照滞后)': '快照仍显示干线运输中',
        '—': '—'}
i = 0
for r in rows:
    if not r['in_scope'] or r['ship'] == '—' and r['oid'] != 'OID-A14':
        continue
    i += 1
    wb_no = '%s%09d' % (tn.get(r['carr'], 'EX'), 2025110500 + i)
    evd = '—' if r['sign'] == '—' else 'POD电子签收凭证#' + wb_no
    key = {'OID-A14': '面单已打但无首扫揽收记录→DL-TR-02归A未发货',
           'OID-B12': '召退指令T0+2h窗口内尚未下发，11-05 09:12签收→拦截失败',
           'OID-C11': '快照显示运输中但POD=11-04 21:40≤T0→按签收凭证归C'}.get(r['oid'], '')
    ws.append([r['oid'], wb_no, r['carr'], r['ship'], r['node'], traj.get(r['node'], r['node']), r['sign'], evd, key])
autowidth(ws, [10, 17, 10, 16, 14, 34, 16, 26, 48]); wrap_all(ws, 4)
ws2 = wb.create_sheet('节点判定口径')
ws2.append(['口径项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('首扫揽收', '承运商首次揽收扫描为「已发货」分界线：有首扫<T0→B类；无首扫（含仅打面单）→A类'),
 ('POD优先', '签收判定以POD签收凭证时间为准；物流快照状态滞后或漏更新时，凭证时间覆盖快照状态'),
 ('跨境节点', '出口清关中/国际干线属承运商不可拦截节点（附件05能力表）；仅支持收件人拒收退运'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_物流轨迹与签收凭证.xlsx')); print('att04 done')

# ============================================================
# 附件05 承运商召退能力与SLA口径
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '承运商召退能力'
write_title(ws, '棉朵BloomBaby · 附件05 承运商召退能力与SLA口径（DL-TR-04/07/08执行输入）', 5)
ws.append([])
hdr = ['承运商', '覆盖范围', '可拦截节点', '不可拦截节点', '召退费用口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
 ['顺丰', '国内（自营App高客单件）', '干线运输中/派送中/驿站待取', '已签收后', '¥8/单（质量成本）'],
 ['京东物流', '国内（京东自营）', '干线运输中/派送中/驿站待取', '已签收后', '¥8/单（质量成本）'],
 ['中通', '国内（天猫/抖音）', '干线运输中/派送中/驿站待取', '已签收后', '¥8/单（质量成本）'],
 ['圆通', '国内（天猫）', '干线运输中/派送中/驿站待取', '已签收后', '¥8/单（质量成本）'],
 ['韵达', '国内（抖音）', '干线运输中/派送中/驿站待取', '已签收后', '¥8/单（质量成本）'],
 ['燕文物流', '跨境（Amazon-US）', '揽收前撤单', '出口清关中/国际干线/境外派送', '拒收退运¥45/单（质量成本）'],
 ['云途物流', '跨境（Amazon-US）', '揽收前撤单', '出口清关中/国际干线/境外派送', '拒收退运¥45/单（质量成本）'],
]:
    ws.append(r)
autowidth(ws, [10, 26, 34, 34, 26]); wrap_all(ws, 4)

ws2 = wb.create_sheet('SLA口径表')
ws2.append(['SLA项', '口径', '责任方']); style_header(ws2, 1, 3)
for a, b, c in [
 ('拦截/召退指令下发', 'T0+2h内全部下发并留指令号（本批47单须于2025-11-05 10:00前完成）', '订单履约部+WMS+承运商'),
 ('A类退款受理', '取消后24h内原路退款受理（货到付款单零退款直接取消）', '订单履约部+支付渠道'),
 ('B类跨境拒收指引', 'T0+24h内客服联系客户完成拒收退运指引并留痕', '客服中心'),
 ('召退物流费用', '国内召退¥8/单、跨境拒收退运¥45/单，全部计入质量成本由公司承担', '财务+品质'),
 ('核验报告时限', 'T0+24h（2025-11-06 08:00前）输出首轮三态分流核验报告', '订单履约部'),
 ('争议升级', '快照/POD冲突、承运商拒退、金额争议→品质与合规联合工作组复核', '联合工作组'),
]:
    ws2.append([a, b, c])
autowidth(ws2, [22, 66, 26]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_承运商召退能力与SLA口径.xlsx')); print('att05 done')

# ============================================================
# deliverable《下架决定在途订单分流核验报告.xlsx》（7 sheets）
# ============================================================
cls_label = {'A': 'A 已付款未发货→拦截', 'B': 'B 已发货在途→召退', 'C': 'C 已签收→正常交付台账'}
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分流总览'
write_title(ws, '棉朵BloomBaby · 下架决定在途订单分流核验报告 · 分流总览（DL-2025-1105-01 · T0=%s）' % BASE, 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
for a, b, c, d in [
 ['候选订单池', '47单（OID-A/B/C/X系列，附件03）', 'DL-TR-01', 'T0时点未闭环+已签收快照'],
 ['在池订单', '43单（含受影响SKU：TG-01/TG-02/BT-240）', '附件02 SKU对照表', '排除4单：OID-X01~X04'],
 ['三态分布', 'A拦截15 / B召退17 / C已签收11（分母=43）', 'DL-TR-02', 'B含跨境不可拦截3、召退失败1'],
 ['A类退款', '¥%.2f（14单退款+1单货到付款零退款）' % sumA, 'DL-TR-03/07', '含预售订金¥20.00（OID-A13）'],
 ['B类在途金额', '¥%.2f（17单）；召退/拒收拟退¥%.2f（16单）' % (sumB_all, sumB_ok), 'DL-TR-04/07', '跨境拒收指引3单¥%.2f' % sumB_cross],
 ['C类已交付台账', '12单 ¥%.2f（正常交付11单¥%.2f+召退失败签收1单¥49.00）' % (sumC_ledger, sumC), 'DL-TR-05', '全部转售后召回客户通知'],
 ['召退物流成本', '¥%.2f（国内13单×¥8+跨境3单×¥45）' % recall_cost, 'DL-TR-07；附件05', '计入质量成本'],
 ['受影响GMV', '¥%.2f（43单受影响行合计）' % gmv, '附件03台账', '受影响件数：TG-01 %d件/TG-02 %d件/BT-240 %d件' % (units_aff['TG-01'], units_aff['TG-02'], units_aff['BT-240'])],
]:
    ws.append([a, b, c, d])
autowidth(ws, [16, 62, 30, 56]); wrap_all(ws, 4)

ws = wb.create_sheet('逐单分流决定')
write_title(ws, '报告 · 逐单分流决定（在池43单：三态+处置动作+拟退款+判定依据）', 10)
ws.append([])
hdr = ['订单号', '渠道', '付款方式', '订单行SKU×数量', '受影响行金额(¥)', 'T0时点判定', '分流', '处置动作', '拟退款(¥)', '判定依据']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in pool:
    basis = {'A': 'DL-TR-02/03：无首扫揽收', 'B': 'DL-TR-02/04：首扫<T0无POD', 'C': 'DL-TR-02/05：POD≤T0'}[r['cls']]
    if r['oid'] == 'OID-A14':
        basis = 'DL-TR-02：面单已打无首扫→未发货归A'
    if r['oid'] == 'OID-B12':
        basis = 'DL-TR-04/05：召退指令前已签收11-05 09:12→转C台账'
    if r['oid'] == 'OID-C11':
        basis = 'DL-TR-02：快照滞后，POD 11-04 21:40≤T0→归C'
    if '跨境' in r['act']:
        basis = 'DL-TR-04：%s不可拦截→拒收退运指引' % r['node']
    ws.append([r['oid'], r['ch'], r['pk'], r['lines'], r['a_amt'],
               ('首扫%s %s' % (r['ship'][5:], r['node'])) if r['ship'] != '—' else '无首扫揽收',
               cls_label[r['cls']], r['act'], r['refund'], basis])
autowidth(ws, [10, 10, 9, 30, 14, 30, 24, 34, 11, 40]); wrap_all(ws, 4)

ws = wb.create_sheet('A类拦截执行清单')
write_title(ws, '报告 · A类已付款未发货拦截清单（15单，T0+2h冻结取消+24h退款受理）', 8)
ws.append([])
hdr = ['订单号', '渠道', '付款方式', '受影响SKU行', '拟退款(¥)', 'WMS冻结指令', '退款口径', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i, r in enumerate(A, 1):
    ws.append([r['oid'], r['ch'], r['pk'], r['lines'], r['refund'], 'WMS-HOLD-%04d' % i,
               {'订金': '退已付订金', '货到付款': '零退款（未付款）'}.get(r['pk'], '原路全额退受影响行'), r['note']])
ws.append([]); ws.append(['合计', '', '', '', sumA, '', '退款分母14单（OID-A15货到付款零退款）', ''])
autowidth(ws, [10, 10, 9, 30, 11, 18, 24, 46]); wrap_all(ws, 4)

ws = wb.create_sheet('B类召退与拒收清单')
write_title(ws, '报告 · B类已发货在途召退/拒收清单（17单：可拦截13+跨境拒收3+失败转办1）', 9)
ws.append([])
hdr = ['订单号', '渠道', '承运商', 'T0时点节点', '受影响SKU行', '在途金额(¥)', '处置动作', '召退指令', '拟退款(¥)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i, r in enumerate(B, 1):
    ws.append([r['oid'], r['ch'], r['carr'], r['node'], r['lines'], r['a_amt'], r['act'],
               'RTN-%04d' % i if '跨境' not in r['act'] else '拒收指引-客服工单',
               r['refund'] if '失败' not in r['act'] else 0.0])
ws.append([]); ws.append(['合计', '', '', '', '', sumB_all,
                          '拟退¥%.2f（16单；OID-B12拦截失败转C台账）' % sumB_ok, '', sumB_ok])
autowidth(ws, [10, 10, 10, 14, 32, 13, 40, 20, 11]); wrap_all(ws, 4)

ws = wb.create_sheet('C类已交付台账')
write_title(ws, '报告 · C类已签收正常交付台账（12单：正常交付11+召退失败签收1，全部转召回通知）', 8)
ws.append([])
hdr = ['订单号', '渠道', 'POD签收时间', '受影响SKU行', '交付金额(¥)', '台账处置', '召回通知转办', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in C_ledger:
    ws.append([r['oid'], r['ch'], r['sign'], r['lines'], r['a_amt'], '正常交付·不拦截·登记台账',
               '转售后召回客户通知流程', r['note']])
ws.append([]); ws.append(['合计', '', '', '', sumC_ledger, '12单', '', ''])
autowidth(ws, [10, 10, 16, 32, 12, 26, 26, 52]); wrap_all(ws, 4)

ws = wb.create_sheet('退款与费用测算')
write_title(ws, '报告 · 退款与召退费用测算（退款基数=受影响SKU行实付金额，DL-TR-07）', 5)
ws.append([])
hdr = ['测算项', '单量', '金额(¥)', '口径', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for a in [
 ['A类拦截退款', len(A), sumA, '受影响行实付；COD零退款/预售退订金', '含OID-A13订金¥20.00'],
 ['B类在途金额', len(B), sumB_all, '17单受影响行金额', '召退/拒收完成后执行退款'],
 ['其中：跨境拒收退运', 3, sumB_cross, '燕文/云途不可拦截→客户拒收退运后退款', 'Amazon-US 3单'],
 ['其中：召退失败转交付', 1, B12['a_amt'], 'OID-B12已签收→转C台账', '退款转召回补偿流程'],
 ['B类拟退款', len(B_ok), sumB_ok, '可拦截13单+跨境3单', '退回入库质检后执行'],
 ['召退物流成本', len(B), recall_cost, '国内13单×¥8+跨境3单×¥45', '公司承担计质量成本'],
 ['C类已交付金额', len(C_ledger), sumC_ledger, '正常交付登记，不产生退款', '11单¥%.2f+B12 ¥49.00' % sumC],
 ['受影响GMV合计', len(pool), gmv, '43单受影响行金额', '=A%.2f+B%.2f+C%.2f' % (sumA_amt, sumB_all, sumC)],
]:
    ws.append(a)
autowidth(ws, [20, 8, 12, 46, 40]); wrap_all(ws, 4)

ws = wb.create_sheet('复核与口径说明')
write_title(ws, '报告 · 复核与闭环清单（8项）+ 口径说明', 4)
ws.append([])
ws.append(['序号', '复核/闭环项', '责任方/依据', '时限']); style_header(ws, ws.max_row, 4)
for a in [
 ('1', '全部拦截/召退指令T0+2h内下发完毕并核对指令号（43单）', '订单履约部 / DL-TR-08', '2025-11-05 10:00前'),
 ('2', 'A类14单退款受理单核销（货到付款OID-A15零退款取消留痕）', '订单履约部+支付 / DL-TR-03', '2025-11-06 08:00前'),
 ('3', '跨境3单（OID-B15~17）客服拒收退运指引全部触达并留痕', '客服中心 / DL-TR-04', '2025-11-06 08:00前'),
 ('4', 'OID-B12召退失败已签收→并入C台账+召回通知工单', '订单履约部 / DL-TR-04/05', '2025-11-05 12:00前'),
 ('5', '混合订单4单（OID-A11/A12/B06/C06）拆单/重发/登记复核', '订单履约部 / DL-TR-06', '2025-11-06 08:00前'),
 ('6', '已交付台账12单全部转售后召回客户通知流程（交接签收）', '售后召回组 / DL-TR-05', '2025-11-06 12:00前'),
 ('7', '召退物流费用¥%.2f计质量成本凭证入账' % recall_cost, '财务 / DL-TR-07', '2025-11-07前'),
 ('8', '快照滞后样本OID-C11通报TMS快照刷新口径，防止误召退', '订单履约部+IT / DL-TR-08', '2025-11-07前'),
]:
    ws.append(list(a))
ws.append([])
ws.append(['说明项', '内容', '', '']); style_header(ws, ws.max_row, 4)
for a, b in [
 ('分流口径', '47候选→43在池（排除OID-X01~X04）→A15/B17/C11；已交付台账12=正常交付11+召退失败1'),
 ('金额口径', 'A退款¥%.2f；B在途¥%.2f（拟退¥%.2f，跨境¥%.2f，失败转C ¥49.00）；C台账¥%.2f；受影响GMV¥%.2f' % (sumA, sumB_all, sumB_ok, sumB_cross, sumC_ledger, gmv)),
 ('件数口径', '受影响件数：TG-01 %d件/TG-02 %d件/BT-240 %d件（合计%d件）' % (units_aff['TG-01'], units_aff['TG-02'], units_aff['BT-240'], sum(units_aff.values()))),
 ('数据来源', '全部结论可由附件01~05按DL-TR-01~08独立复算'),
]:
    ws.append([a, b, '', ''])
autowidth(ws, [7, 66, 34, 24]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '下架决定在途订单分流核验报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    t0=BASE,
    decision='DL-2025-1105-01', event='QE-2025-1103-02',
    affected_sku=sorted(AFF),
    orders=dict(candidate=n_all, in_pool=n_pool, excluded=len(X),
                A=len(A), B=len(B), C=len(C), C_ledger=len(C_ledger),
                B_fail=1, B_cross=sum(1 for r in B if '跨境' in r['act']),
                B_linehaul=sum(1 for r in B if r['node'] == '干线运输中'),
                B_dispatch=sum(1 for r in B if r['node'] == '派送中'),
                B_station=sum(1 for r in B if r['node'] == '驿站待取')),
    money=dict(A_refund=sumA, A_amt=sumA_amt, B_intransit=sumB_all, B_refund_plan=sumB_ok,
               B_cross_refund=sumB_cross, C_ledger_amt=sumC_ledger, C_normal=sumC,
               B12_amt=B12['a_amt'], gmv=gmv, recall_cost=recall_cost),
    units=units_aff, mixed_orders=mixed,
    edge=dict(label_no_pickup='OID-A14', presale='OID-A13', cod='OID-A15',
              snapshot_lag='OID-C11', fail_signed='OID-B12',
              cross=['OID-B15', 'OID-B16', 'OID-B17'],
              excluded=['OID-X01', 'OID-X02', 'OID-X03', 'OID-X04']),
    per_order={r['oid']: dict(cls=r['cls'], act=r['act'], a_amt=r['a_amt'], refund=r['refund']) for r in pool},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
