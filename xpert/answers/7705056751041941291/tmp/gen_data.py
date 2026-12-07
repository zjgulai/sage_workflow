#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056751041941291 · 交易异常处理工作流/核验订单支付状态
场景：2025-11-03 双11开售前夜，财务结算组对10-28~11-02批次59单做支付状态核验，
渠道侧支付状态 vs 支付网关流水逐单比对，输出《支付状态核验表》。
产出：attachments 4份 + deliverables 1份 + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import openpyxl
from xlsx_common import write_title, style_header, autowidth, wrap_all
import wave32_common as W

BASE = '/Users/pray/project/xpert/answers/7705056751041941291'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

D = W.build_all()
ORDERS = [o for o in D['orders'] if W.D('2025-10-28') <= o['order_date'] <= W.D('2025-11-02')]
assert len(ORDERS) == 59, len(ORDERS)
SNAP_STR = '2025-11-03 10:00'
CH_FULL = {'AMZ-US':'Amazon US','AMZ-DE':'Amazon DE','AMZ-UK':'Amazon UK',
           'TT-US':'TikTok Shop US','TT-UK':'TikTok Shop UK','ML-MX':'MercadoLibre MX',
           'SF-US':'Shopify US','SF-EU':'Shopify EU'}
PAY_LABEL = {'已支付':'已支付','已付款':'已付款','支付处理中':'支付处理中',
             '待付款':'待付款','支付失败':'支付失败','已退款':'已退款','部分退款':'部分退款'}

def txns_of(ono): return [t for t in D['txns'] if t['order_no'] == ono]

# ================= 核验引擎 =================
PAY_TYPES = ('auth', 'capture', 'escrow_hold', 'charge')

def verify(o):
    """返回 dict(verdict, sev, checks[list of (rule,result,detail)], expected)"""
    txns = txns_of(o['order_no'])
    paid, ccy = o['paid'], o['ccy']
    ch = o['ch']
    checks = []
    def ck(rule, ok, detail, sev=None):
        checks.append(dict(rule=rule, ok=ok, detail=detail, sev=sev))
    if o['pay_method'] == 'cod':
        has_txn = len(txns) > 0
        ck('PAY-01', not has_txn, '货到付款单无网关流水（豁免）', 'P2' if has_txn else None)
        verdict = '豁免-COD' if not has_txn else '异常'
        sev = None if not has_txn else 'P1'
        return dict(verdict=verdict, sev=sev, checks=checks, expected='待付款',
                    ref_total=0.0, n_txn=len(txns))
    succ = [t for t in txns if t['status'] == 'success']
    pay_succ = [t for t in succ if t['type'] in PAY_TYPES]
    refunds = [t for t in succ if t['type'] == 'refund']
    captures = [t for t in pay_succ if t['type'] == 'capture']
    escrows = [t for t in pay_succ if t['type'] == 'escrow_hold']
    charges = [t for t in pay_succ if t['type'] == 'charge']
    auths = [t for t in pay_succ if t['type'] == 'auth']
    # 渠道收款成功口径
    if ch.startswith('TT'):
        paid_ok = [t for t in escrows]
        primary = escrows[-1] if escrows else None
    elif ch.startswith('ML'):
        paid_ok = charges
        primary = charges[-1] if charges else None
    else:
        paid_ok = captures
        primary = captures[-1] if captures else None
    auth_ok = bool(auths)
    # 退款合计
    ref_total = round(sum(t['amount'] for t in refunds), 2)
    # ---- PAY-01 流水存在性：渠道声称有资金事件但无任何成功支付/退款流水 ----
    claimed_fund = o['channel_status'] in ('已支付', '已付款', '已退款', '部分退款', '支付处理中')
    ck('PAY-01', (len(pay_succ) > 0 or bool(refunds)) or not claimed_fund,
       f'支付类成功流水{len(pay_succ)}条/退款流水{len(refunds)}条/渠道状态={o["channel_status"]}',
       'P1' if claimed_fund and not pay_succ and not refunds else None)
    # ---- PAY-06 重复扣款 ----
    n_cap = len(captures) + len(charges) + len(escrows)
    ck('PAY-06', n_cap <= 1, f'成功扣款/托管笔数={n_cap}', 'P0' if n_cap > 1 else None)
    # ---- PAY-03 金额一致 ----
    if primary is not None:
        diff = round(primary['amount'] - paid, 2)
        ok_amt = abs(diff) <= 0.01
        sev_amt = None if ok_amt else ('P1' if abs(diff) > 1.0 else 'P2')
        ck('PAY-03', ok_amt, f"{primary['type']}金额{primary['amount']:.2f} vs 实付{paid:.2f} 差{diff:+.2f}", sev_amt)
    else:
        ck('PAY-03', True, '无成功扣款流水，金额比对不适用')
    # ---- PAY-04 币种一致 ----
    bad_ccy = [t for t in pay_succ + refunds if t['ccy'] != ccy]
    ck('PAY-04', not bad_ccy, f"币种不一致流水{len(bad_ccy)}条" + (f"（{bad_ccy[0]['ccy']}≠{ccy}）" if bad_ccy else ''), 'P1' if bad_ccy else None)
    # ---- PAY-07 退款后扣款冲突 ----
    conflict = False
    if refunds:
        first_ref = min(t['time'] for t in refunds)
        later_pay = [t for t in paid_ok if t['time'] > first_ref]
        if later_pay:
            conflict = True
            ck('PAY-07', False, f"退款{first_ref}后仍有成功扣款{later_pay[0]['type']}@{later_pay[0]['time']}", 'P0')
        else:
            ck('PAY-07', True, '无退款后扣款')
    else:
        ck('PAY-07', True, '无退款流水')
    # ---- PAY-08 部分退款状态滞后 ----
    partial_refund = 0 < ref_total < paid - 0.005
    ck('PAY-08', not (partial_refund and o['channel_status'] not in ('部分退款', '已退款')),
       f"部分退款{ref_total:.2f}/{paid:.2f}，渠道状态={o['channel_status']}",
       'P2' if (partial_refund and o['channel_status'] not in ('部分退款', '已退款')) else None)
    # ---- PAY-05 时效 ----
    from datetime import datetime as _dt
    snap = _dt.fromisoformat(SNAP_STR)
    timing_issues = []
    if ch.startswith('TT'):
        pend = [t for t in txns if t['type'] == 'escrow_hold' and t['status'] == 'pending']
        for t in pend:
            age_h = (snap - _dt.fromisoformat(t['time'])).total_seconds() / 3600
            if age_h > 24:
                timing_issues.append(f"TT待付款{age_h:.0f}h>24h应自动取消")
    else:
        # auth窗口
        win = {'stripe': 7, 'paypal': 29}.get(o['pay_method'], 30)
        for t in auths:
            if not captures and not charges and not escrows:
                age_d = (snap - _dt.fromisoformat(t['time'])).days
                if age_d > win:
                    timing_issues.append(f"{o['pay_method']}授权{age_d}天>{win}天未扣款")
        # Amazon已发货自动capture缺失>24h（AMZ特有：发货即自动扣款）
        if ch.startswith('AMZ') and not paid_ok and auth_ok and o['ship_status'] == '已发货':
            sd = _dt.fromisoformat(o['ship_date'] + ' 23:59')
            if (snap - sd).total_seconds() > 24 * 3600:
                timing_issues.append(f"已发货{o['ship_date']}超24h未capture")
    ck('PAY-05', not timing_issues, '；'.join(timing_issues) if timing_issues else '时效合规', 'P1' if timing_issues else None)
    # ---- PAY-02 状态一致性（最后判定，基于网关事实） ----
    # 推导网关事实状态
    if conflict:
        expected = '状态冲突'
    elif ref_total >= paid - 0.005 and (paid_ok or refunds):
        expected = '已退款'
    elif partial_refund:
        expected = '部分退款'
    elif paid_ok:
        expected = '已付款' if ch.startswith('TT') else '已支付'
    elif any(t['type'] == 'escrow_hold' for t in txns):
        expected = '待付款'          # TT pending托管
    elif auth_ok:
        expected = '支付处理中'
    else:
        failed = [t for t in txns if t['status'] == 'failed']
        expected = '支付失败' if failed else '待付款'
    voided = [t for t in txns if t['type'] == 'capture' and t['status'] == 'void']
    if voided and not captures:
        expected = '支付处理中' if auth_ok else expected
    st_match = (o['channel_status'] == expected)
    sev_st = None
    if not st_match:
        if expected == '状态冲突':
            sev_st = 'P0'
        elif o['channel_status'] in ('已支付', '已付款') and expected == '支付处理中' and auth_ok:
            sev_st = 'P0'            # 声称已扣款但仅授权（capture void等）
        elif o['channel_status'] in ('部分退款', '已退款') or expected in ('部分退款', '已退款'):
            sev_st = 'P2'            # 退款类状态滞后/超前
        elif o['channel_status'] in ('已支付', '已付款', '已退款', '部分退款') and expected in ('待付款', '支付处理中', '支付失败'):
            # PAY-02 备选解读（第三轮口径切换）：规则字面「渠道声称已支付/已付款/已退款
            # 但网关无有效扣款→P0」——本分支 expected 均无成功扣款（待付款/处理中/失败），
            # 已支付/已付款/已退款三态按字面判 P0（零流水亦属"无有效扣款"）；
            # 「部分退款」声称不在规则列举态，保留 P1。
            sev_st = 'P0' if o['channel_status'] in ('已支付', '已付款', '已退款') else 'P1'
        else:
            sev_st = 'P1'
    ck('PAY-02', st_match, f"渠道状态={o['channel_status']} vs 网关推导={expected}", sev_st)
    # ---- 汇总判定 ----
    sevs = [c['sev'] for c in checks if c['sev']]
    if sevs:
        sev = 'P0' if 'P0' in sevs else ('P1' if 'P1' in sevs else 'P2')
        verdict = f'异常-{sev}'
    else:
        verdict = '核验通过'
        sev = None
    return dict(verdict=verdict, sev=sev, checks=checks, expected=expected,
                ref_total=ref_total, n_txn=len(txns))

RESULTS = []
for o in ORDERS:
    v = verify(o)
    RESULTS.append(dict(order=o, **v))

# ================= 附件01 待核验订单清单 =================
def build_att01():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '待核验订单'
    write_title(ws, '待核验订单清单（下单窗口2025-10-28~11-02，支付核验快照2025-11-03 10:00 UTC+8）', 17)
    ws.append([])
    ws.append(['数据口径', '渠道导出订单主数据+渠道侧支付状态；实付金额=商品实付+运费+税费（原币）；发货状态按发货日≤快照日判定', '', '', '', '', '', '', '', '', '', '', '', '', '', '', ''])
    ws.append([])
    hdr = ['订单号', '渠道', '站点/国家', '下单时间', '渠道支付状态', '支付方式', '支付网关',
           '商品金额', '运费', '税费', '优惠金额', '实付金额', '币种', '收货国',
           '发货状态', '发货日期', '买家ID', '买家风险']
    ws.append(hdr); style_header(ws, ws.max_row, 17)
    for o in ORDERS:
        ws.append([o['order_no'], CH_FULL[o['ch']], o['country'], o['order_dt'].strftime('%Y-%m-%d %H:%M'),
                   PAY_LABEL.get(o['channel_status'], o['channel_status']), o['pay_method'],
                   o['gateway'] if o['pay_method'] != 'cod' else '—(货到付款)',
                   o['goods'], o['ship'], o['tax'], o['discount'], o['paid'], o['ccy'],
                   o['country'], o['ship_status'], o['ship_date'], o['buyer_id'], o['risk']])
    ws.append([])
    ws.append(['合计', '', '', '', '', '', '', round(sum(o['goods'] for o in ORDERS), 2),
               round(sum(o['ship'] for o in ORDERS), 2), round(sum(o['tax'] for o in ORDERS), 2),
               round(sum(o['discount'] for o in ORDERS), 2), round(sum(o['paid'] for o in ORDERS), 2),
               '', '', '', '', '', '', len(ORDERS)])
    autowidth(ws, [20, 15, 8, 17, 12, 14, 18, 11, 9, 9, 10, 11, 7, 9, 10, 12, 13, 9]); wrap_all(ws, 4)
    wb.save(os.path.join(ATT, '附件01_待核验订单清单.xlsx'))

# ================= 附件02 支付网关流水 =================
def build_att02():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '支付流水'
    write_title(ws, '支付网关流水（覆盖附件01全部59单；快照2025-11-03 10:00 UTC+8）', 10)
    ws.append([])
    ws.append(['数据口径', 'txn类型：auth=授权 capture=扣款 escrow_hold=TikTok托管 charge=ML扣款 refund=退款 void=作废；状态：success/failed/pending/void', '', '', '', '', '', '', '', ''])
    ws.append([])
    hdr = ['流水号', '订单号', '渠道', '支付网关', '交易类型', '交易状态', '金额', '币种', '交易时间', '备注']
    ws.append(hdr); style_header(ws, ws.max_row, 10)
    ono_set = {o['order_no'] for o in ORDERS}
    rows = [t for t in D['txns'] if t['order_no'] in ono_set]
    for t in rows:
        ws.append([t['txn_id'], t['order_no'], CH_FULL[t['ch']], t['gateway'], t['type'],
                   t['status'], t['amount'], t['ccy'], t['time'], t['note']])
    ws.append([])
    ws.append(['合计', '', '', '', '', '', round(sum(t['amount'] for t in rows if t['status'] == 'success'), 2), '', len(rows), '条流水'])
    autowidth(ws, [15, 20, 15, 18, 12, 10, 11, 7, 17, 34]); wrap_all(ws, 4)
    wb.save(os.path.join(ATT, '附件02_支付网关流水.xlsx'))

# ================= 附件03 渠道支付规则 =================
def build_att03():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道支付模式'
    write_title(ws, '渠道支付模式与扣款时效规则（PAY-CH-2025-11版）', 8)
    ws.append([]); ws.append(['规则编号', '渠道', '支付模式', '授权/托管窗口', '扣款时点', '渠道状态枚举', '备注'])
    style_header(ws, ws.max_row, 7)
    for r in [
     ('PAY-CH-01', 'Amazon US/DE/UK', '授权(auth)→发货后扣款(capture)', 'auth有效期30个自然日',
      '发货后自动capture；已发货订单应在发货后24h内完成扣款', '已支付/支付处理中/待付款/支付失败/已退款/部分退款',
      'capture被void视为未扣款，渠道状态须回退'),
     ('PAY-CH-02', 'TikTok Shop US/UK', '下单即扣款入平台托管(escrow_hold)', '无授权窗口',
      '下单即托管；买家确认收货后结算给商家', '已付款/待付款/退款中/已退款/部分退款',
      '待付款超24h未完成支付自动取消'),
     ('PAY-CH-03', 'MercadoLibre MX', '钱包/银行卡即时扣款(charge)；支持货到付款(COD)', '无授权窗口',
      '下单即时扣款；COD单无网关流水，发货前完成信用审核', '已支付/待付款/已退款/部分退款',
      'COD单豁免PAY-01流水匹配'),
     ('PAY-CH-04', 'Shopify US（Stripe）', '授权(auth)→capture', 'Stripe授权后7个自然日内须扣款',
      '发货/履约后capture；超期授权自动失效', '已支付/支付处理中/支付失败/已退款/部分退款', '—'),
     ('PAY-CH-05', 'Shopify US/EU（PayPal）', '授权(auth)→capture', 'PayPal授权后29个自然日内须扣款',
      '订单履约后capture', '已支付/支付处理中/支付失败/已退款/部分退款', '—'),
    ]: ws.append(list(r))
    ws.append([])
    ws.append(['状态映射', '已支付/已付款=存在成功扣款流水（AMZ/SF/ML=已支付，TT=已付款）；支付处理中=授权成功未扣款且在窗口内；待付款=未完成支付或COD；支付失败=最新授权失败；已退款=退款成功≥实付；部分退款=0<退款<实付', '', '', '', '', '', ''])
    autowidth(ws, [14, 20, 40, 32, 36, 44, 30]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件03_渠道支付规则.xlsx'))

# ================= 附件04 核验规则 =================
def build_att04():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则'
    write_title(ws, '支付状态核验规则 PAY-01~08 与异常分级（FIN-PAY-2025-11版）', 6)
    ws.append([]); ws.append(['规则编号', '检查项', '判定口径', '违规等级', '处置建议', '备注'])
    style_header(ws, ws.max_row, 6)
    for r in [
     ('PAY-01', '订单-流水匹配', '每单须存在≥1条支付类成功流水（auth/capture/escrow_hold/charge）或退款流水；ML货到付款(COD)单豁免', 'P1', '向支付网关调单补流水；确认是否绕过网关', 'COD豁免见PAY-CH-03'),
     ('PAY-02', '渠道状态一致性', '渠道支付状态须与网关流水推导状态一致（映射见附件03状态映射）；渠道声称已支付/已付款/已退款但网关无有效扣款→P0', 'P0/P1/P2', '以网关事实为准回写渠道状态；资金类矛盾升级财务', '分级见备注列'),
     ('PAY-03', '金额一致性', '成功扣款/托管金额=订单实付金额，容差±0.01原币；差异>1.00→P1，≤1.00→P2', 'P1/P2', '核对是否含税费/附加费/平台券抵扣', '—'),
     ('PAY-04', '币种一致性', '流水币种=订单币种', 'P1', '向网关核实结算币种配置', '—'),
     ('PAY-05', '支付时效', 'TT待付款>24h应自动取消；Stripe auth>7天/PayPal>29天/Amazon auth>30天未capture；Amazon已发货订单capture缺失>24h', 'P1', '催办扣款/取消重下/评估库存释放', '以快照2025-11-03 10:00计时'),
     ('PAY-06', '重复扣款', '同一订单成功扣款/托管笔数>1', 'P0', '立即发起重复扣款退款，通知买家', '—'),
     ('PAY-07', '退款后扣款冲突', '退款成功流水时间早于成功扣款流水时间（退款后又扣款）；或渠道标已退款但扣款仍成功', 'P0', '冲正重复扣款，核查退款链路', '—'),
     ('PAY-08', '部分退款状态滞后', '存在部分退款成功流水但渠道状态未更新为部分退款/已退款', 'P2', '回写渠道状态，通知结算组', '—'),
    ]: ws.append(list(r))
    ws.append([])
    ws.append(['核验结论', '每单输出：核验通过 / 豁免-COD / 异常-P0 / 异常-P1 / 异常-P2；异常单须列明命中规则编号与处置建议', '', '', '', ''])
    autowidth(ws, [10, 18, 60, 10, 34, 26]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件04_支付核验规则与异常分级.xlsx'))

# ================= Deliverable =================
def build_deliverable():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验总表'
    write_title(ws, '支付状态核验表（59单，快照2025-11-03 10:00 UTC+8）', 12)
    ws.append([])
    hdr = ['订单号', '渠道', '渠道支付状态', '网关推导状态', '实付金额', '币种',
           '核验结论', '命中规则', '异常明细', '流水笔数', '处置建议']
    ws.append(hdr); style_header(ws, ws.max_row, 11)
    ADVICE = {'P0': '升级财务+支付网关，24h内处理', 'P1': '支付专员核查，48h内处理',
              'P2': '运营回写状态/对账，72h内处理'}
    for r in RESULTS:
        o = r['order']
        bad = [c for c in r['checks'] if not c['ok']]
        rules_hit = '；'.join(sorted({c['rule'] for c in bad})) or '—'
        detail = '；'.join(c['detail'] for c in bad if not c['ok'])[:120] or '—'
        if r['verdict'] == '核验通过':
            advice = '无需处理'
        elif r['verdict'] == '豁免-COD':
            advice = 'COD单发货前完成信用审核'
        else:
            advice = ADVICE.get(r['sev'], '')
        ws.append([o['order_no'], CH_FULL[o['ch']], o['channel_status'], r['expected'],
                   o['paid'], o['ccy'], r['verdict'], rules_hit, detail, r['n_txn'], advice])
    ws.append([])
    ws.append(['合计', '', '', '', '', '', '', '', '', '', ''])
    autowidth(ws, [20, 15, 12, 12, 11, 7, 12, 16, 60, 9, 30]); wrap_all(ws, 4)

    ws2 = wb.create_sheet('异常清单')
    write_title(ws2, '支付异常订单清单（命中PAY规则的订单）', 9)
    ws2.append([])
    ws2.append(['订单号', '渠道', '实付金额', '币种', '渠道状态', '网关推导', '命中规则', '违规等级', '处置建议'])
    style_header(ws2, ws2.max_row, 9)
    for r in RESULTS:
        if r['verdict'].startswith('异常'):
            o = r['order']
            bad = [c for c in r['checks'] if not c['ok']]
            ws2.append([o['order_no'], CH_FULL[o['ch']], o['paid'], o['ccy'], o['channel_status'],
                        r['expected'], '；'.join(c['rule'] for c in bad), r['sev'],
                        {'P0':'升级财务+支付网关24h内处理','P1':'支付专员核查48h内','P2':'运营回写/对账72h内'}[r['sev']]])
    autowidth(ws2, [20, 15, 11, 7, 12, 12, 14, 9, 32]); wrap_all(ws2, 3)

    ws3 = wb.create_sheet('汇总统计')
    write_title(ws3, '核验汇总（分母=59单待核验批次）', 4)
    ws3.append([]); ws3.append(['维度', '类别', '单量', '备注'])
    style_header(ws3, ws3.max_row, 4)
    from collections import Counter
    vc = Counter(r['verdict'] for r in RESULTS)
    rows = []
    for k in ['核验通过', '豁免-COD', '异常-P0', '异常-P1', '异常-P2']:
        rows.append(['核验结论', k, vc.get(k, 0), ''])
    for k, v in sorted(Counter(c['rule'] for r in RESULTS for c in r['checks'] if not c['ok']).items()):
        rows.append(['命中规则', k, v, ''])
    for k, v in sorted(Counter(r['order']['channel_status'] for r in RESULTS).items()):
        rows.append(['渠道支付状态', k, v, '分母59'])
    for r in rows: ws3.append(list(r))
    autowidth(ws3, [12, 16, 8, 30]); wrap_all(ws3, 3)
    wb.save(os.path.join(DEL, '支付状态核验表.xlsx'))

build_att01(); build_att02(); build_att03(); build_att04(); build_deliverable()

# ================= derived.json =================
def ser(o):
    return {k: (v.isoformat() if hasattr(v, 'isoformat') else v) for k, v in o.items()
            if k not in ('txns', 'items')}

vc = {}
from collections import Counter
vc = dict(Counter(r['verdict'] for r in RESULTS))
rule_hit = dict(Counter(c['rule'] for r in RESULTS for c in r['checks'] if not c['ok']))
derived = dict(
    n=len(ORDERS), verdicts=vc, rule_hits=rule_hit,
    results=[dict(order_no=r['order']['order_no'], ch=r['order']['ch'],
                  ch_name=r['order']['ch_name'], paid=r['order']['paid'], ccy=r['order']['ccy'],
                  channel_status=r['order']['channel_status'], expected=r['expected'],
                  verdict=r['verdict'], sev=r['sev'], n_txn=r['n_txn'],
                  bad=[dict(rule=c['rule'], detail=c['detail'], sev=c['sev']) for c in r['checks'] if not c['ok']])
            for r in RESULTS],
    anomalies={k: v for k, v in D['anomalies'].items()},
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('orders:', len(ORDERS), 'verdicts:', vc, 'rule_hits:', rule_hit)
for r in RESULTS:
    if r['verdict'] != '核验通过':
        print(' ', r['order']['order_no'], r['verdict'], r['expected'],
              [c['rule'] for c in r['checks'] if not c['ok']])
