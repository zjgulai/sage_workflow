#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056861184069419 · 交易异常处理工作流/匹配订单处理规则
场景：2025-11-05 双11开售首日，36笔新订单待分流，按规则库R-01~R-09+R-99首匹配定通道。
产出：attachments 4份 + deliverables 1份 + tmp/derived.json
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import openpyxl
from xlsx_common import write_title, style_header, autowidth, wrap_all
import wave32_common as W

BASE = '/Users/pray/project/xpert/answers/7705056861184069419'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

D = W.build_all()
ORDERS = [o for o in D['orders'] if o['order_date'] >= W.D('2025-11-03')]
assert len(ORDERS) == 36, len(ORDERS)
CH_FULL = {'AMZ-US':'Amazon US','AMZ-DE':'Amazon DE','AMZ-UK':'Amazon UK',
           'TT-US':'TikTok Shop US','TT-UK':'TikTok Shop UK','ML-MX':'MercadoLibre MX',
           'SF-US':'Shopify US','SF-EU':'Shopify EU'}
USD_EQ = {'USD': 1.0, 'EUR': 1/0.91, 'GBP': 1.27, 'MXN': 1/17.32}
def paid_usd(o): return round(o['paid'] * USD_EQ[o['ccy']], 2)

# ================= 规则库（首匹配，优先级从小到大） =================
# cond: (field, op, value) 列表，全部满足=命中；op: eq/ne/gt/ge/lt/le/in_
RULES = [
 dict(rid='R-01', name='高风险买家冻结', pri=1, action='RISK_FREEZE', chan='风控冻结-人工复核', sla='4h',
      cond=[('risk','eq','高风险')], note='命中即冻结，不进入履约'),
 dict(rid='R-02', name='VIP直播单优先履约', pri=2, action='VIP_LIVE_PASS', chan='自动通过-VIP直播专属履约', sla='1h',
      cond=[('vip','eq','是'),('live','eq',1)], note='达人直播+VIP双标签'),
 dict(rid='R-03', name='大件高值人工审核', pri=3, action='BIG_REVIEW', chan='人工审核-大件高值', sla='2h',
      cond=[('method','eq','D'),('paid_usd','ge',150)], note='配送方式D且实付USD等值≥150'),
 dict(rid='R-04', name='偏远/跨区风险审核', pri=4, action='REMOTE_REVIEW', chan='人工审核-偏远跨区', sla='4h',
      cond=[('region_hit','eq',1)], note='MX-R偏远地区 或 EU-OT+关注买家'),
 dict(rid='R-05', name='关注买家抽检', pri=5, action='WATCH_REVIEW', chan='人工抽检-关注买家', sla='2h',
      cond=[('risk','eq','关注')], note='风控关注名单买家'),
 dict(rid='R-06', name='直播标准单', pri=6, action='LIVE_PASS', chan='自动通过-直播履约通道', sla='1h',
      cond=[('live','eq',1)], note='达人直播带货单'),
 dict(rid='R-07', name='优惠券订单', pri=7, action='COUPON_PASS', chan='自动通过-券核销确认', sla='1h',
      cond=[('coupon','ne','')], note='使用平台/店铺优惠券'),
 dict(rid='R-08', name='小额直通', pri=8, action='SMALL_PASS', chan='自动通过-小额直通', sla='0.5h',
      cond=[('paid_usd','lt',60)], note='实付USD等值<60'),
 dict(rid='R-99', name='标准自动通过', pri=99, action='STD_PASS', chan='自动通过-标准履约', sla='0.5h',
      cond=[], note='默认规则'),
]

def o_attrs(o):
    return dict(risk=o['risk'], vip=o['vip'], live=o['live'], coupon=o['coupon'],
                method=o['method'], paid_usd=paid_usd(o),
                region=o['buyer_region'],
                region_hit=1 if (o['buyer_region'] == 'MX-R' or
                                 (o['buyer_region'] == 'EU-OT' and o['risk'] == '关注')) else 0)

def match(o):
    a = o_attrs(o); hits = []
    for rule in RULES:
        ok = True; trace = []
        for f, op, v in rule['cond']:
            av = a[f]
            if op == 'eq': good = av == v
            elif op == 'ne': good = av != v
            elif op == 'gt': good = av > v
            elif op == 'ge': good = av >= v
            elif op == 'lt': good = av < v
            elif op == 'le': good = av <= v
            trace.append(f"{f}{'=' if op=='eq' else {'ne':'≠','gt':'>','ge':'≥','lt':'<','le':'≤'}.get(op,op)}{v}→{'✓' if good else '✗'}(实际{av})")
            if not good: ok = False; break
        if ok:
            hits.append((rule, '且'.join(trace) if trace else '无条件-默认命中'))
            return rule, '且'.join(trace) if trace else '默认规则R-99', a
    return RULES[-1], '默认规则R-99', a

RESULTS = []
for o in ORDERS:
    rule, trace, a = match(o)
    RESULTS.append(dict(order=o, attrs=a, rule=rule, trace=trace))

# ================= 附件01 待分流订单清单 =================
def build_att01():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '待分流订单'
    write_title(ws, '待分流订单清单（下单窗口2025-11-03~11-05，分流快照2025-11-05 18:00 UTC+8）', 16)
    ws.append([])
    ws.append(['数据口径', '双11开售首日新订单池；实付USD等值=实付原币×折算系数（EUR÷0.91/GBP×1.27/MXN÷17.32）；配送方式按单件≥5kg或总重≥8kg→D、总重≥2kg→S判定', '', '', '', '', '', '', '', '', '', '', '', '', '', ''])
    ws.append([])
    hdr = ['订单号', '渠道', '下单时间', '实付金额', '币种', '实付USD等值', '配送方式', '订单总重kg',
           '商品明细(SKU×数量)', '买家ID', '买家地区', '风险等级', 'VIP', '直播单', '优惠券', '支付方式']
    ws.append(hdr); style_header(ws, ws.max_row, 16)
    for o in ORDERS:
        ws.append([o['order_no'], CH_FULL[o['ch']], o['order_dt'].strftime('%Y-%m-%d %H:%M'),
                   o['paid'], o['ccy'], paid_usd(o), o['method'], o['total_w'], o['item_str'],
                   o['buyer_id'], o['buyer_region'], o['risk'], o['vip'], '是' if o['live'] else '否',
                   o['coupon'] or '无', o['pay_method']])
    autowidth(ws, [20, 15, 17, 11, 7, 12, 9, 10, 36, 13, 10, 9, 6, 8, 10, 14]); wrap_all(ws, 4)
    wb.save(os.path.join(ATT, '附件01_待分流订单清单.xlsx'))

# ================= 附件02 订单处理规则库 =================
def build_att02():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '规则库'
    write_title(ws, '订单处理规则库 RT-2025-11版（首匹配：按优先级从小到大，命中即止）', 8)
    ws.append([]); ws.append(['规则编号', '优先级', '规则名称', '命中条件（全部满足=AND）', '动作编码', '处理通道', 'SLA', '备注'])
    style_header(ws, ws.max_row, 8)
    for r in RULES:
        conds = {'risk':'买家风险等级','vip':'VIP标记','live':'直播单标记','coupon':'优惠券',
                 'method':'配送方式','paid_usd':'实付USD等值','region_hit':'偏远/跨区标记'}
        cdesc = '；'.join(f"{conds.get(f,f)}{'=' if op=='eq' else {'ne':'≠','gt':'>','ge':'≥','lt':'<','le':'≤'}.get(op,op)}{v}" for f,op,v in r['cond']) or '无条件（默认规则）'
        ws.append([r['rid'], r['pri'], r['name'], cdesc, r['action'], r['chan'], r['sla'], r['note']])
    ws.append([])
    ws.append(['口径', '优先级数字小者先判；同一订单只匹配一条规则；字段口径见附件04字段字典', '', '', '', '', '', ''])
    autowidth(ws, [10, 8, 18, 56, 14, 22, 8, 36]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件02_订单处理规则库.xlsx'))

# ================= 附件03 买家风险档案 =================
def build_att03():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '买家档案'
    write_title(ws, '买家风险与白名单档案（B2C买家池，2025-11-05快照）', 8)
    ws.append([]); ws.append(['买家ID', '国家', '地区', '风险等级', 'VIP', '风控备注/白名单说明', '', ''])
    style_header(ws, ws.max_row, 8)
    seen = {}
    for o in ORDERS:
        if o['buyer_id'] in seen: continue
        seen[o['buyer_id']] = 1
        ws.append([o['buyer_id'], o['buyer_country'], o['buyer_region'], o['risk'], o['vip'], o['buyer_note'], '', ''])
    autowidth(ws, [13, 8, 10, 9, 6, 40, 4, 4]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件03_买家风险与白名单档案.xlsx'))

# ================= 附件04 匹配口径 =================
def build_att04():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '匹配口径'
    write_title(ws, '规则匹配口径与字段字典（MATCH-SPEC-2025-11版）', 5)
    ws.append([]); ws.append(['条款', '内容', '', '', ''])
    style_header(ws, ws.max_row, 5)
    for r in [
     ('M-01 匹配语义', '按规则库优先级从小到大逐条判定，订单命中第一条满足全部条件的规则即止；未命中任何条件规则的订单由R-99默认规则承接。'),
     ('M-02 条件语义', '规则条件为AND关系（全部满足才命中）；条件字段取值见字段字典；region_hit=1当且仅当买家地区=MX-R 或（买家地区=EU-OT且风险等级=关注）。'),
     ('M-03 金额折算', '实付USD等值=实付原币金额×系数：USD×1.0、EUR÷0.91、GBP×1.27、MXN÷17.32，保留2位小数。'),
     ('M-04 配送方式', '配送方式按订单总重与最大单件重判定：任一单件≥5.0kg或总重≥8.0kg→D大件货运；总重≥2.0kg→S标准快递；否则→E小包经济。'),
     ('M-05 地区定义', 'MX-R=墨西哥偏远地区（需转运）；EU-OT=欧盟其他站点（法/意/西等）；US-W/US-C/US-E=美国西/中/东部；EU-DE/EU-UK=德国/英国。'),
     ('M-06 输出要求', '每单输出：命中规则编号、规则名称、动作编码、处理通道、SLA、命中条件轨迹（逐条件判定结果）；汇总按动作编码统计单量并标注分母=36。'),
    ]: ws.append(list(r))
    ws.append([])
    ws.append(['字段字典', 'risk=买家风险等级(正常/关注/高风险)；vip=VIP标记(是/否)；live=直播单标记(1/0)；coupon=优惠券(空=无)；method=配送方式(E/S/D)；paid_usd=实付USD等值；region_hit=偏远/跨区标记(1/0)', '', '', ''])
    autowidth(ws, [16, 110, 4, 4, 4]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件04_规则匹配口径与字段字典.xlsx'))

# ================= Deliverable =================
def build_deliverable():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '匹配结果总表'
    write_title(ws, '订单规则匹配结果表（36单，快照2025-11-05 18:00 UTC+8）', 11)
    ws.append([])
    hdr = ['订单号', '渠道', '实付USD等值', '配送方式', '买家地区/风险', '命中规则', '规则名称',
           '动作编码', '处理通道', 'SLA', '命中条件轨迹']
    ws.append(hdr); style_header(ws, ws.max_row, 11)
    for r in RESULTS:
        o = r['order']; ru = r['rule']
        ws.append([o['order_no'], CH_FULL[o['ch']], paid_usd(o), o['method'],
                   f"{o['buyer_region']}/{o['risk']}", ru['rid'], ru['name'],
                   ru['action'], ru['chan'], ru['sla'], r['trace']])
    ws.append([])
    ws.append(['合计', '', '', '', '', '', '', '', '', '', len(RESULTS)])
    autowidth(ws, [20, 15, 13, 9, 14, 9, 16, 14, 22, 7, 80]); wrap_all(ws, 4)

    ws2 = wb.create_sheet('分流汇总')
    write_title(ws2, '分流结果汇总（分母=36单）', 5)
    ws2.append([]); ws2.append(['动作编码', '规则', '处理通道', '单量', '占比(分母36)'])
    style_header(ws2, ws2.max_row, 5)
    from collections import Counter
    ac = Counter(r['rule']['action'] for r in RESULTS)
    for ru in RULES:
        n = ac.get(ru['action'], 0)
        if n: ws2.append([ru['action'], ru['name'], ru['chan'], n, f'{n}/36={n/36*100:.1f}%'])
    autowidth(ws2, [16, 20, 26, 8, 14]); wrap_all(ws2, 3)

    ws3 = wb.create_sheet('口径说明')
    write_title(ws3, '口径与边界说明', 2)
    ws3.append([])
    for t in [
     '①匹配语义：首匹配，优先级从小到大，命中即止；R-99为默认兜底。',
     '②金额口径：实付USD等值折算（EUR÷0.91/GBP×1.27/MXN÷17.32）。',
     '③region_hit=1：MX-R任意买家 或 EU-OT+关注买家；R-04先于R-05判定，故EU-OT+关注单归REMOTE_REVIEW而非WATCH_REVIEW。',
     '④R-02先于R-03：VIP直播BB-1000大件单归VIP_LIVE_PASS而非BIG_REVIEW；R-01高风险优先于一切。',
     '⑤SLA为分流后首次处理时限：自动通过类≤1h，人工审核类2~4h。',
    ]: ws3.append([t, ''])
    autowidth(ws3, [110, 4]); wrap_all(ws3, 3)
    wb.save(os.path.join(DEL, '订单规则匹配结果表.xlsx'))

build_att01(); build_att02(); build_att03(); build_att04(); build_deliverable()

from collections import Counter
ac = Counter(r['rule']['action'] for r in RESULTS)
rc = Counter(r['rule']['rid'] for r in RESULTS)
derived = dict(n=len(RESULTS), actions=dict(ac), rules=dict(rc),
               results=[dict(order_no=r['order']['order_no'], ch=r['order']['ch'],
                             paid_usd=r['attrs']['paid_usd'], method=r['order']['method'],
                             rid=r['rule']['rid'], action=r['rule']['action'],
                             chan=r['rule']['chan'], sla=r['rule']['sla'], trace=r['trace'])
                       for r in RESULTS])
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('orders:', len(RESULTS))
print('rules:', dict(sorted(rc.items())))
print('actions:', dict(ac))
