#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 阶段1盲答：按PAY-CH-01~05 + PAY-01~08 对59单逐单核验（仅依据附件01/02/03/04）
import openpyxl
from datetime import datetime, timedelta

BASE = '/Users/pray/project/xpert/answers/7705056751041941291'
SNAP = datetime(2025,11,3,10,0)  # 快照 2025-11-03 10:00 UTC+8

# ---- 附件01 订单 ----
wb = openpyxl.load_workbook(f'{BASE}/attachments/附件01_待核验订单清单.xlsx', data_only=True)
ws = wb.active
orders = {}
for row in ws.iter_rows(min_row=4, values_only=True):
    if not row[0] or str(row[0]) in ('合计',) or not str(row[0]).startswith(('AMZ','TT','ML','SF')):
        continue
    oid, ch, site, ot, cstatus, payway, gw, goods, freight, tax, disc, paid, ccy, country, ship_st, ship_dt, buyer, brisk = (list(row[:18]) + [None]*18)[:18]
    orders[oid] = dict(channel=ch, site=site, order_time=ot, cstatus=cstatus, payway=payway, gw=gw,
                       paid=float(paid), ccy=ccy, country=country, ship_st=ship_st, ship_dt=ship_dt,
                       buyer=buyer, brisk=brisk)
print('orders:', len(orders))

# ---- 附件02 流水 ----
wb2 = openpyxl.load_workbook(f'{BASE}/attachments/附件02_支付网关流水.xlsx', data_only=True)
ws2 = wb2.active
txns = {}
for row in ws2.iter_rows(min_row=6, values_only=True):
    if not row[1] or str(row[1]) in ('合计',):
        continue
    tid, oid, ch, gw, ttype, tstatus, amt, ccy, ttime, memo = row[:10]
    txns.setdefault(oid, []).append(dict(tid=tid, ttype=ttype, tstatus=tstatus, amt=float(amt),
                                         ccy=ccy, ttime=ttime, memo=memo or ''))
print('txn orders:', len(txns), 'total txns:', sum(len(v) for v in txns.values()))

CH_MAP = {  # 渠道 -> (支付模式, auth窗口规则)
 'Amazon US':('AMZ','amazon_auth30'), 'Amazon DE':('AMZ','amazon_auth30'), 'Amazon UK':('AMZ','amazon_auth30'),
 'TikTok Shop US':('TT','tt_escrow'), 'TikTok Shop UK':('TT','tt_escrow'),
 'MercadoLibre MX':('ML','ml_charge'),
 'Shopify US':('SF','sf_stripe7' ), 'Shopify EU':('SF','sf_stripe7'),
}
# Shopify payway区分 stripe/paypal
PAY_SUCCESS_TYPES = {'capture','escrow_hold','charge'}  # 成功扣款/托管
AUTH_TYPE = 'auth'

def dt(s):
    if not s: return None
    s = str(s)[:16]
    for fmt in ('%Y-%m-%d %H:%M','%Y-%m-%d'):
        try: return datetime.strptime(s, fmt)
        except ValueError: pass
    return None

results = []
for oid, o in orders.items():
    tl = txns.get(oid, [])
    mode = o['channel']
    rules_hit = []
    sev = None  # P0>P1>P2
    note = []
    # 分类流水
    succ_charge = [t for t in tl if t['ttype'] in PAY_SUCCESS_TYPES and t['tstatus']=='success']
    succ_auth   = [t for t in tl if t['ttype']==AUTH_TYPE and t['tstatus']=='success']
    fail_auth   = [t for t in tl if t['ttype']==AUTH_TYPE and t['tstatus']=='failed']
    refunds     = [t for t in tl if t['ttype']=='refund' and t['tstatus']=='success']
    voids       = [t for t in tl if t['tstatus']=='void']
    pendings    = [t for t in tl if t['tstatus']=='pending']
    is_cod = (o['payway']=='cod')
    gw_mode = 'AMZ' if mode.startswith('Amazon') else ('TT' if mode.startswith('TikTok') else ('ML' if mode.startswith('Mercado') else 'SF'))

    # ---- 推导网关状态 ----
    refund_total = sum(t['amt'] for t in refunds)
    if refunds and refund_total >= o['paid'] - 0.005 and succ_charge:
        # 已退款需退款≥实付；若退款在扣款前发生(PAY-07)另算
        derived = '已退款'
    elif refunds and 0 < refund_total < o['paid'] - 0.005:
        derived = '部分退款'
    elif succ_charge:
        derived = '已支付'
    elif succ_auth:
        derived = '支付处理中'
    elif fail_auth and not succ_auth:
        derived = '支付失败'
    elif is_cod:
        derived = '待付款(COD)'
    else:
        derived = '待付款'

    # ---- PAY-01 订单-流水匹配 ----
    # 口径：支付类流水记录（auth/capture/escrow_hold/charge/refund，含failed/pending——
    # 支付失败/待付款状态本身由网关记录定义，存在记录即证明经网关路由；
    # PAY-01本意是抓完全无网关流水的绕过单）
    has_pay_txn = bool(tl)
    if is_cod:
        note.append('COD豁免PAY-01')
    elif not has_pay_txn:
        rules_hit.append('PAY-01'); sev = sev or 'P1'; note.append('无任何支付流水')
    elif not (succ_charge or refunds):
        if succ_auth:
            note.append('仅授权未扣款')
        elif fail_auth:
            note.append('授权失败记录在案，渠道支付失败状态一致')
        elif pendings:
            note.append('存在pending流水（支付未完成）')

    # ---- PAY-02 渠道状态一致性 ----
    cs = o['cstatus']
    # 渠道声称已支付/已付款/已退款但无有效扣款
    claimed_paid = cs in ('已支付','已付款')
    if claimed_paid and not succ_charge:
        # 特例: void capture视为未扣款
        rules_hit.append('PAY-02'); sev = 'P0'; note.append(f'渠道标{cs}但网关无成功扣款(capture void={bool(voids)})')
    # 已退款但仍有成功扣款(且退款早于扣款→PAY-07另计)
    if cs in ('已退款','部分退款'):
        if cs=='已退款' and not (refunds and refund_total>=o['paid']-0.005):
            rules_hit.append('PAY-02'); sev = sev or 'P1'; note.append('渠道标已退款但退款<实付')
        if cs=='部分退款' and not refunds:
            rules_hit.append('PAY-02'); sev = sev or 'P1'; note.append('渠道标部分退款但无退款流水')
    # 推导状态与渠道状态大体一致性(非P0项)
    # 支付处理中: auth成功未扣款
    if cs=='支付处理中' and not (succ_auth and not succ_charge):
        rules_hit.append('PAY-02'); sev = sev or 'P2'; note.append('渠道标支付处理中但网关推导不符')
    if cs=='支付失败' and not (fail_auth and not succ_auth and not succ_charge):
        rules_hit.append('PAY-02'); sev = sev or 'P2'; note.append('渠道标支付失败但网关推导不符')
    if cs=='待付款' and (succ_charge or succ_auth):
        rules_hit.append('PAY-02'); sev = sev or 'P2'; note.append('渠道标待付款但网关已有授权/扣款')
    # TT待付款但escrow pending→一致; ML COD待付款→豁免

    # ---- PAY-03 金额一致性 ----
    for t in succ_charge:
        diff = abs(t['amt'] - o['paid'])
        if diff > 1.00:
            rules_hit.append('PAY-03'); sev = sev or 'P1'; note.append(f"扣款{t['amt']}{t['ccy']}vs实付{o['paid']}{o['ccy']}差{round(diff,2)}>1.00")
        elif diff > 0.01:
            rules_hit.append('PAY-03'); sev = sev or 'P2'; note.append(f"金额差{round(diff,2)}在(0.01,1.00]")

    # ---- PAY-04 币种一致性 ----
    for t in succ_charge:
        if t['ccy'] != o['ccy']:
            rules_hit.append('PAY-04'); sev = sev or 'P1'; note.append(f"流水币种{t['ccy']}≠订单币种{o['ccy']}")

    # ---- PAY-05 支付时效 ----
    if gw_mode=='TT':
        if cs=='待付款' or derived=='待付款':
            ot = dt(o['order_time'])
            if ot and (SNAP-ot) > timedelta(hours=24):
                rules_hit.append('PAY-05'); sev = sev or 'P1'; note.append(f"TT待付款超24h未自动取消(下单{ot})")
    if gw_mode=='SF':
        # stripe auth>7d / paypal auth>29d 未capture
        win = 7 if o['payway']=='stripe' else 29
        if succ_auth and not succ_charge:
            at = min(dt(t['ttime']) for t in succ_auth)
            if (SNAP-at).days > win:
                rules_hit.append('PAY-05'); sev = sev or 'P1'; note.append(f"{o['payway']}授权超{win}天未capture")
    if gw_mode=='AMZ':
        # auth>30d未capture
        if succ_auth and not succ_charge:
            at = min(dt(t['ttime']) for t in succ_auth)
            if (SNAP-at).days > 30:
                rules_hit.append('PAY-05'); sev = sev or 'P1'; note.append('Amazon授权超30天未capture')
        # 已发货订单capture缺失>24h
        if o['ship_st']=='已发货' and succ_auth and not succ_charge:
            sd = dt(o['ship_dt'])
            # capture应在发货后24h内; 发货日+1天10:00? 用发货日期00:00+24h近似→发货次日同刻
            if sd and (SNAP - (sd+timedelta(days=1))) > timedelta(0):
                rules_hit.append('PAY-05'); sev = sev or 'P1'; note.append(f"已发货{sd.date()}但capture缺失>24h")

    # ---- PAY-06 重复扣款 ----
    if len(succ_charge) > 1:
        rules_hit.append('PAY-06'); sev = 'P0'; note.append(f"成功扣款/托管{len(succ_charge)}笔")

    # ---- PAY-07 退款后扣款冲突 ----
    # 退款成功时间早于成功扣款时间（退款后又扣款）；正常"先扣款后退款"不违规
    for r in refunds:
        rt = dt(r['ttime'])
        for c in succ_charge:
            ct = dt(c['ttime'])
            if rt and ct and rt < ct:
                rules_hit.append('PAY-07'); sev = 'P0'; note.append(f"退款{rt}早于扣款{ct}")

    # ---- PAY-08 部分退款状态滞后 ----
    if refunds and 0 < refund_total < o['paid'] - 0.005 and cs not in ('部分退款','已退款'):
        rules_hit.append('PAY-08'); sev = sev or 'P2'; note.append(f"存在部分退款{refund_total}但渠道状态仍为{cs}")

    # ---- 结论 ----
    if is_cod:
        verdict = '豁免-COD'
    elif sev=='P0': verdict='异常-P0'
    elif sev=='P1': verdict='异常-P1'
    elif sev=='P2': verdict='异常-P2'
    else: verdict='核验通过'
    # 网关推导状态(渠道口径名)
    gmap = {'已支付':'已支付','已付款':'已付款','支付处理中':'支付处理中','支付失败':'支付失败','已退款':'已退款','部分退款':'部分退款','待付款':'待付款','待付款(COD)':'待付款'}
    gstatus = gmap.get(derived, derived)
    if gw_mode=='TT' and derived in ('已支付',): gstatus='已付款'
    results.append(dict(oid=oid, channel=mode, cstatus=cs, gw_status=gstatus, paid=o['paid'], ccy=o['ccy'],
                        verdict=verdict, rules=rules_hit, note=';'.join(note)))

from collections import Counter
print(Counter(r['verdict'] for r in results))
for r in results:
    if r['verdict']!='核验通过' and r['verdict']!='豁免-COD':
        print(r['oid'], r['channel'], '渠道:',r['cstatus'],'网关:',r['gw_status'], r['verdict'], r['rules'], '|', r['note'])
    elif r['verdict']=='豁免-COD':
        print(r['oid'], r['channel'], '渠道:',r['cstatus'],'网关:',r['gw_status'], r['verdict'])
