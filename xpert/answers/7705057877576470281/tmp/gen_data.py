#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057877576470281 · 退换货与退款工作流/计算客户退款金额
场景：2025-11-05 18:00快照，18笔退款申请待按退款政策计算客户应退金额。
产出：attachments 4份 + deliverables 1份 + tmp/derived.json
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import openpyxl
from xlsx_common import write_title, style_header, autowidth, wrap_all
import wave32_common as W
from decimal import Decimal, ROUND_HALF_UP

BASE = '/Users/pray/project/xpert/answers/7705057877576470281'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

D = W.build_all()
OMAP = {o['order_no']: o for o in D['orders']}
CH_FULL = {'AMZ-US':'Amazon US','AMZ-DE':'Amazon DE','AMZ-UK':'Amazon UK',
           'TT-US':'TikTok Shop US','TT-UK':'TikTok Shop UK','ML-MX':'MercadoLibre MX',
           'SF-US':'Shopify US','SF-EU':'Shopify EU'}
MERCHANT_R = {'质量问题','错发','少发','描述不符'}   # 商家责任：不扣运费/重上架费
BUYER_R = {'不喜欢','尺寸不合适','主观退货'}          # 买家责任：扣退货运费+重上架费15%
r2 = W.r2

# RF-07 要求 ROUND_HALF_UP 两位小数：金额链路必须先转 Decimal 再运算，
# 否则 float 中间结果（如 70.44+14.35=84.78999999999999）会把 .xx5 边界值压到下一档。
D2 = Decimal
def _dec(x):
    return D2(str(x))
def _q2(x):
    """Decimal 输入 → ROUND_HALF_UP 两位 Decimal"""
    return x.quantize(D2('0.01'), rounding=ROUND_HALF_UP)

# (order_no, scope, reason, kind, note)  scope: 'full' | [(sku,qty)] | ('pct',比率)
# kind: '退货退款' | '仅退款'
CASES = [
 ('AMZ-US-251020-001','full','质量问题','退货退款','全套婴儿床五金生锈'),
 ('AMZ-DE-251021-002','full','错发','退货退款','发错颜色需整单退'),
 ('AMZ-UK-251022-003',[('CM-Winter',1)],'不喜欢','退货退款','买家改变主意退1件'),
 ('TT-US-251020-004',[('SC-250',1)],'尺寸不合适','退货退款','睡袋尺码偏小退1件'),
 ('TT-UK-251020-005','full','质量问题','退货退款','恒温毯不加热整单退'),
 ('ML-MX-251021-006',[('PT-03',1)],'描述不符','退货退款','页数与详情页不符退1册'),
 ('SF-US-251020-007',[('PT-03',1)],'少发','仅退款','少发1册图册仅退款补偿'),
 ('SF-EU-251020-008','full','质量问题','退货退款','防摔床垫异味整单退'),
 ('AMZ-US-251028-001',[('FW-80',2)],'不喜欢','退货退款','婴儿背带退2条'),
 ('AMZ-DE-251029-006',('pct',0.30),'描述不符','仅退款','围嘴图案与描述不符按30%补偿'),
 ('AMZ-UK-251029-007',('pct',0.50),'描述不符','退货退款','换季外套色差按50%退货退款'),
 ('TT-US-251029-009','full','质量问题','退货退款','轻便婴儿车轮子异响整单退'),
 ('TT-UK-251029-011',[('BF-150',2)],'尺寸不合适','退货退款','隔尿裙尺码不合退2条'),
 ('ML-MX-251030-008','full','错发','退货退款','圣诞限定款发错整单退'),
 ('SF-US-251029-014',[('CS-200',1)],'质量问题','退货退款','学步车刹车失灵退1台'),
 ('AMZ-DE-251030-001',[('NB-Pull',3)],'不喜欢','退货退款','拉绳玩具退3个'),
 ('SF-EU-251031-005',[('BF-150',1)],'描述不符','仅退款','连体衣成分标注不符仅退款'),
 ('TT-UK-251104-007',[('HT-01',1)],'不喜欢','退货退款','保温杯套退1只'),
]
assert len(CASES) == 18

# ============ 行级金额拆解 ============
def line_breakdown(o):
    """返回 [{sku,qty,unit,line_goods,line_disc,line_net,line_tax}]；折扣/税按行净额占比分摊，尾差入末行。
    内部全程 Decimal（RF-07），返回值转 float 供下游写 xlsx/json。"""
    goods, disc, tax, gp = (_dec(o[k]) for k in ('goods', 'discount', 'tax', 'goods_paid'))
    items = o['items']; n = len(items)
    lines = []
    cum_d = D2(0); cum_t = D2(0)
    for i, (sku, q) in enumerate(items):
        lg = _q2(_dec(W.unit_price(sku, o['ccy'])) * q)
        if i == n - 1:
            ld = _q2(disc - cum_d); lt = _q2(tax - cum_t)
        else:
            ld = _q2(disc * lg / goods) if goods else D2(0)
            ln_pre = _q2(lg - ld)
            lt = _q2(tax * ln_pre / gp) if gp else D2(0)
        cum_d += ld; cum_t += lt
        lines.append(dict(sku=sku, qty=q, unit=W.unit_price(sku, o['ccy']),
                          line_goods=float(lg), line_disc=float(ld),
                          line_net=float(_q2(lg - ld)), line_tax=float(lt)))
    return lines

def refund_calc(o, scope, reason, kind):
    """返回 dict(base, ship_deduct, restock, refund, lines_detail, rules_hit)"""
    lines = line_breakdown(o)
    lmap = {l['sku']: l for l in lines}
    detail = []   # 本次退款涉及的行
    base = D2(0)
    if scope == 'full':
        # 全额：商品行净额+行税+运费+运费税 全退 → 即订单实付
        for l in lines:
            detail.append((l, l['qty']))
        base = _dec(o['paid'])
    elif isinstance(scope, tuple) and scope[0] == 'pct':
        pct = _dec(scope[1])
        for l in lines:
            amt = _q2((_dec(l['line_net']) + _dec(l['line_tax'])) * pct)
            detail.append((l, f'{scope[1]*100:.0f}%'))
            base += amt
    else:
        for sku, q in scope:
            l = lmap[sku]
            share = _dec(q) / _dec(l['qty'])
            amt = _q2((_dec(l['line_net']) + _dec(l['line_tax'])) * share)
            detail.append((l, q))
            base += amt
    base = _q2(base)
    # 扣除项
    merchant = reason in MERCHANT_R
    ship_deduct = D2(0); restock = D2(0)
    if kind == '退货退款' and not merchant:
        ship_deduct = _dec(o['ship'])                # RF-04 买家责任退货运费=订单运费
        goods_net_ret = sum(_q2(_dec(l['line_net']) * _dec(q) / _dec(l['qty']))
                            for l, q in detail if isinstance(q, (int, float)))
        restock = _q2(goods_net_ret * D2('0.15'))    # RF-05 重上架费15%行净额
    refund = _q2(max(D2(0), base - ship_deduct - restock))
    refund = min(refund, _dec(o['paid']))            # RF-06 上限=订单实付
    rules = ['RF-02','RF-03','RF-07']
    rules.append('RF-01' if scope == 'full' else 'RF-08')
    if kind == '仅退款': rules.append('RF-09')
    if ship_deduct or restock: rules += ['RF-04','RF-05']
    rules.append('RF-06')
    return dict(base=float(base), ship_deduct=float(ship_deduct), restock=float(restock),
                refund=float(refund), detail=detail, rules=sorted(set(rules), key=lambda x: int(x.split('-')[1])))

RESULTS = []
for ono, scope, reason, kind, note in CASES:
    o = OMAP[ono]
    c = refund_calc(o, scope, reason, kind)
    RESULTS.append(dict(case_no=f'RF-{ono[-9:]}', order_no=ono, ch=o['ch'], ch_full=CH_FULL[o['ch']],
                        scope_desc=('全额' if scope == 'full' else
                                    f"按{scope[1]*100:.0f}%" if isinstance(scope, tuple) else
                                    '、'.join(f'{s}×{q}' for s, q in scope)),
                        reason=reason, kind=kind, note=note,
                        paid=o['paid'], ccy=o['ccy'], coupon=o['coupon'] or '无',
                        **c))

# ============ 附件01 退款申请清单 ============
def build_att01():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '退款申请清单'
    write_title(ws, '退款申请清单（快照2025-11-05 18:00 UTC+8，申请池18笔）', 10)
    ws.append([])
    ws.append(['数据口径', '申请关联订单均出自B2C订单池；scope=退款范围（full=整单/按件=指定SKU×数量/pct=按比例）；reason=退款原因（决定责任归属）；kind=退货退款或仅退款；金额均为订单原币', '', '', '', '', '', '', '', ''])
    ws.append([])
    hdr = ['申请号', '订单号', '渠道', '退款范围', '退款原因', '退款类型', '订单实付', '币种', '备注']
    ws.append(hdr); style_header(ws, ws.max_row, 9)
    for r in RESULTS:
        ws.append([r['case_no'], r['order_no'], r['ch_full'], r['scope_desc'], r['reason'], r['kind'],
                   r['paid'], r['ccy'], r['note']])
    autowidth(ws, [17, 20, 15, 18, 12, 10, 10, 7, 34]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件01_退款申请清单.xlsx'))

# ============ 附件02 退款政策规则 ============
def build_att02():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '退款政策规则'
    write_title(ws, '退款金额计算政策 RF-2025-11版（全部规则必须入附件，计算唯一依据）', 4)
    ws.append([]); ws.append(['规则编号', '规则名称', '内容', ''])
    style_header(ws, ws.max_row, 4)
    for row in [
     ('RF-01','全额退款','scope=full时退款=订单实付paid全额（商品+运费+税费全退），不再扣减任何项目。'),
     ('RF-02','折扣分摊','优惠券折扣按各SKU行商品金额占订单商品总额比例分摊至行（line_disc），保留2位小数，尾差计入最后一行；行净额line_net=line_goods-line_disc。'),
     ('RF-03','税费分摊','税费按各行行净额占商品实付(goods_paid)比例分摊至行（line_tax），保留2位小数，尾差计入最后一行；按件/按比例退款时行退款额=line_net×退量占比+line_tax×退量占比。'),
     ('RF-04','退货运费','退货退款且原因为买家责任（不喜欢/尺寸不合适/主观退货）时，扣除退货运费=订单原运费ship（凭退货物流单据）；商家责任（质量问题/错发/少发/描述不符）与仅退款不扣运费。按件退货不退还订单运费。'),
     ('RF-05','重上架费','退货退款且买家责任且商品完好可二次销售时，收取重上架费=所退行行净额×15%；商家责任与仅退款不收。'),
     ('RF-06','退款上限','单笔退款金额≤订单实付paid；计算结果为负时按0计。'),
     ('RF-07','币种与舍入','全部按订单原币计算，不做汇率转换；每步r2四舍五入保留2位小数（ROUND_HALF_UP）。'),
     ('RF-08','按件退款基数','按件退货退款基数=Σ(所退行line_net+line_tax)×(退量/行量)；不含订单运费与其税额。'),
     ('RF-09','仅退款','kind=仅退款（不退实物）时不扣退货运费与重上架费，基数同RF-08或按比例/整单口径。'),
    ]: ws.append(list(row))
    ws.append([])
    ws.append(['责任归属', '商家责任：质量问题/错发/少发/描述不符；买家责任：不喜欢/尺寸不合适/主观退货', '', ''])
    autowidth(ws, [10, 14, 120, 4]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件02_退款政策规则.xlsx'))

# ============ 附件03 订单金额基线 ============
def build_att03():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单金额基线'
    write_title(ws, '退款申请关联订单的金额基线（供行级拆解复核）', 11)
    ws.append([]); ws.append(['订单号', '渠道', '商品行明细(SKU×数量)', '商品总额goods', '优惠券', '折扣discount', '商品实付goods_paid',
                              '运费ship', '税费tax', '订单实付paid', '币种'])
    style_header(ws, ws.max_row, 11)
    seen = set()
    for r in RESULTS:
        if r['order_no'] in seen: continue
        seen.add(r['order_no']); o = OMAP[r['order_no']]
        ws.append([r['order_no'], r['ch_full'], o['item_str'], o['goods'], o['coupon'] or '无', o['discount'],
                   o['goods_paid'], o['ship'], o['tax'], o['paid'], o['ccy']])
    autowidth(ws, [20, 15, 30, 11, 10, 10, 13, 9, 9, 10, 7]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件03_订单金额基线.xlsx'))

# ============ 附件04 计算口径 ============
def build_att04():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '计算口径'
    write_title(ws, '退款金额计算口径与舍入标准（RF-SPEC-2025-11版）', 3)
    ws.append([]); ws.append(['条款', '内容', ''])
    style_header(ws, ws.max_row, 3)
    for r in [
     ('C-01 行拆解', '每SKU行：line_goods=unit_price×数量；line_disc=订单discount按line_goods占goods比例分摊；line_net=line_goods-line_disc；line_tax=订单tax按line_net占goods_paid比例分摊；分摊均保留2位、尾差入末行。'),
     ('C-02 退款基数', 'full→订单实付paid；pct→Σ(line_net+line_tax)×比率；按件→Σ(所退行line_net+line_tax)×退量占比。运费及其税额仅在full时退还。'),
     ('C-03 扣除顺序', '先算退款基数→扣退货运费(RF-04)→扣重上架费(RF-05)→下限0、上限paid(RF-06)。'),
     ('C-04 单位价格', 'unit_price=SKU美元价×渠道币种系数（USD×1/EUR×0.91/GBP÷1.27/MXN×17.32），保留2位。'),
     ('C-05 输出要求', '每笔输出：退款基数、运费扣除、重上架费、应退金额、命中规则、行级拆解；汇总按命中规则与退款类型统计，分母=18。'),
    ]: ws.append(list(r))
    autowidth(ws, [12, 120, 4]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件04_计算口径与舍入标准.xlsx'))

    # SKU美元价表：C-04 单位价格公式的价格基准（修复A类缺陷：价表原缺失）
    ws2 = wb.create_sheet('SKU美元价表')
    write_title(ws2, 'SKU美元价表（在售SKU零售价，美元USD；快照2025-11-05）', 3)
    ws2.append([])
    ws2.append(['数据口径', 'unit_price=SKU美元价×渠道币种系数（USD×1/EUR×0.91/GBP÷1.27/MXN×17.32），保留2位（见C-04）；SKU美元价为商品页零售价（retail），不含运费与税费', '', ''])
    ws2.append([])
    ws2.append(['SKU', '品名', 'SKU美元价(USD)']); style_header(ws2, ws2.max_row, 3)
    for code in sorted(W.SKU.keys()):
        name, _w, usd = W.SKU[code]
        ws2.append([code, name, usd])
    autowidth(ws2, [12, 26, 16]); wrap_all(ws2, 2)
    wb.save(os.path.join(ATT, '附件04_计算口径与舍入标准.xlsx'))

# ============ Deliverable ============
def build_deliverable():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '退款计算总表'
    write_title(ws, '客户退款金额计算表（18笔，快照2025-11-05 18:00 UTC+8）', 14)
    ws.append([])
    hdr = ['申请号', '订单号', '渠道', '退款范围', '退款原因', '退款类型', '订单实付', '币种',
           '退款基数', '运费扣除', '重上架费', '应退金额', '命中规则', '备注']
    ws.append(hdr); style_header(ws, ws.max_row, 14)
    for r in RESULTS:
        ws.append([r['case_no'], r['order_no'], r['ch_full'], r['scope_desc'], r['reason'], r['kind'],
                   r['paid'], r['ccy'], r['base'], r['ship_deduct'], r['restock'], r['refund'],
                   '、'.join(r['rules']), r['note']])
    ws.append([])
    ws.append(['合计', '', '', '', '', '', '', '', round(sum(r['base'] for r in RESULTS),2),
               round(sum(r['ship_deduct'] for r in RESULTS),2), round(sum(r['restock'] for r in RESULTS),2),
               round(sum(r['refund'] for r in RESULTS),2), '', ''])
    autowidth(ws, [17, 20, 15, 16, 12, 10, 10, 7, 11, 10, 10, 10, 16, 30]); wrap_all(ws, 4)

    ws2 = wb.create_sheet('行级计算明细')
    write_title(ws2, '退款行级拆解明细（折扣/税分摊与退量占比）', 8)
    ws2.append([])
    hdr2 = ['申请号', '订单号', 'SKU', '行量', '退量/占比', '单价', '行商品额', '行折扣', '行净额', '行税额', '本行退款基数']
    ws2.append(hdr2); style_header(ws2, ws2.max_row, 11)
    for r in RESULTS:
        for l, q in r['detail']:
            if isinstance(q, (int, float)):
                line_ref = float(_q2((_dec(l['line_net']) + _dec(l['line_tax']))
                                     * _dec(q) / _dec(l['qty'])))
                qd = f'{q}/{l["qty"]}'
            else:
                # pct scope: 按比率
                pctv = _dec(r['scope_desc'].replace('按','').replace('%','')) / D2(100)
                line_ref = float(_q2((_dec(l['line_net']) + _dec(l['line_tax'])) * pctv))
                qd = r['scope_desc']
            ws2.append([r['case_no'], r['order_no'], l['sku'], l['qty'], qd, l['unit'],
                        l['line_goods'], l['line_disc'], l['line_net'], l['line_tax'], line_ref])
    autowidth(ws2, [17, 20, 12, 7, 10, 9, 11, 10, 10, 9, 13]); wrap_all(ws2, 3)

    ws3 = wb.create_sheet('汇总统计')
    write_title(ws3, '退款计算汇总（分母=18笔，多币种不混算）', 4)
    ws3.append([]); ws3.append(['维度', '类别', '单量', '应退金额合计(原币混合仅参考)'])
    style_header(ws3, ws3.max_row, 4)
    from collections import Counter
    for dim, key in [('退款类型','kind'), ('退款原因','reason'), ('命中规则','rules')]:
        ws3.append([f'—— {dim} ——', '', '', ''])
        if dim == '命中规则':
            cnt = Counter()
            for r in RESULTS:
                for rl in r['rules']: cnt[rl] += 1
            for k in sorted(cnt, key=lambda x: int(x.split('-')[1])):
                amt = round(sum(r['refund'] for r in RESULTS if k in r['rules']), 2)
                ws3.append([dim, k, cnt[k], amt])
        else:
            cnt = Counter(r[key] for r in RESULTS)
            for k, v in cnt.most_common():
                amt = round(sum(r['refund'] for r in RESULTS if r[key] == k), 2)
                ws3.append([dim, k, v, amt])
    autowidth(ws3, [12, 16, 8, 26]); wrap_all(ws3, 3)

    ws4 = wb.create_sheet('口径说明')
    write_title(ws4, '口径与边界说明', 2)
    ws4.append([])
    for t in [
     '①行拆解：折扣按行商品额占比、税费按行净额占商品实付比分摊，均保留2位、尾差入末行（RF-02/RF-03）。',
     '②退款基数：full=订单实付；pct=行净额+行税×比率；按件=所退行净额+行税×退量占比；运费仅full退还（RF-08）。',
     '③扣除：买家责任退货退款扣订单运费+15%重上架费；商家责任与仅退款不扣（RF-04/RF-05/RF-09）。',
     '④上限与舍入：退款≤订单实付、负值按0；原币计算ROUND_HALF_UP两位（RF-06/RF-07）。',
     '⑤汇总金额跨币种混合仅作参考，各笔应退金额均为订单原币。',
    ]: ws4.append([t, ''])
    autowidth(ws4, [110, 4]); wrap_all(ws4, 3)
    wb.save(os.path.join(DEL, '退款金额计算表.xlsx'))

build_att01(); build_att02(); build_att03(); build_att04(); build_deliverable()

from collections import Counter
derived = dict(n=len(RESULTS),
               kind=dict(Counter(r['kind'] for r in RESULTS)),
               reason=dict(Counter(r['reason'] for r in RESULTS)),
               results=[dict(case_no=r['case_no'], order_no=r['order_no'], ch=r['ch'],
                             scope=r['scope_desc'], reason=r['reason'], kind=r['kind'],
                             paid=r['paid'], ccy=r['ccy'], base=r['base'],
                             ship_deduct=r['ship_deduct'], restock=r['restock'],
                             refund=r['refund'], rules=r['rules'], note=r['note'])
                       for r in RESULTS])
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('cases:', len(RESULTS))
for r in RESULTS:
    print(r['case_no'], r['order_no'], r['scope_desc'], r['reason'], r['kind'],
          'base', r['base'], 'ship', r['ship_deduct'], 'restock', r['restock'], '=>', r['refund'], r['ccy'])
