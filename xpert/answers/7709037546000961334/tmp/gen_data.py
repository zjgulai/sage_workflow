#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037546000961334 核销客户回款记录（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby跨境回款核销——东南亚/欧美分销商外币到账核销（USD/EUR/THB/MYR/SGD五币种）
# +汇率差处理（账面汇率vs实际到账汇率差额计入财务费用-汇兑损益）+手续费扣除（银行中间行费/平台佣金）
# +坏账冲销判例（长期逾期无法收回）+币种归集与外币余额管理+核销台账输出。
# 核销基准日2026-01-31（月末）；12张应收发票 × 14笔到账（含1笔无票预收）。
# 口径（附件05 RC规则）：核销粒度=外币金额；到账按gross外币额匹配发票、手续费单独费用化；
# 汇兑损益=核销外币额×(实际到账汇率-账面汇率)；手续费FCY×实际到账汇率折人民币；
# 尾差容差=发票额0.5%且折合≤¥500；坏账冲销=逾期≥180天+≥3次书面催收+法务评估无法收回+财务总监审批。
# 自包含：发票/到账/费率/资信全部内联；样式复用 tmp/package_template/xlsx_common.py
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

CUT = dt.date(2026, 1, 31)          # 核销基准日（月末）
CCY_NAME = {'USD': '美元', 'EUR': '欧元', 'THB': '泰铢', 'MYR': '林吉特', 'SGD': '新加坡元'}
# 手续费费率表：渠道费率 + 各币种固定费（外币扣除）
FEE = {
    'SWIFT':    {'rate': 0.008, 'name': 'SWIFT银行电汇',
                 'fixed': {'USD': 30.0, 'EUR': 25.0, 'THB': 700.0, 'MYR': 80.0, 'SGD': 40.0}},
    'PAYONEER': {'rate': 0.012, 'name': 'Payoneer第三方收款平台',
                 'fixed': {c: 0.0 for c in CCY_NAME}},
}
# 币种归集参数（附件03）
OPENING = {'USD': 120000.0, 'EUR': 45000.0, 'THB': 800000.0, 'MYR': 150000.0, 'SGD': 60000.0}  # 期初外币账户余额
FLOAT_NEED = {'USD': 90000.0, 'EUR': 35000.0, 'THB': 600000.0, 'MYR': 110000.0, 'SGD': 50000.0}  # 30天运营备付外币需求
TAIL_PCT = 0.005      # 尾差容差：发票额0.5%
TAIL_CNY = 500.0      # 尾差容差：折合人民币≤¥500
BAD_DAYS = 180        # 坏账冲销：逾期≥180天

def fee_fcy(gross, ch, ccy):
    f = FEE[ch]
    return round(gross * f['rate'] + f['fixed'][ccy], 2)

# ============================================================
# 分销商（9家，附件01/04共用）
# ============================================================
DISTS = {
 'D01': dict(name='曼谷宝贝Depot（泰国）', ctry='泰国', region='东南亚', ccy='THB',
             credit=800000, grade='A', terms=60, note='2025年框经销，账期60天'),
 'D02': dict(name='Klang 宝贝贸易（马来西亚）', ctry='马来西亚', region='东南亚', ccy='MYR',
             credit=600000, grade='B+', terms=60, note='区域批发，账期60天'),
 'D03': dict(name='Islands Baby Mart（新加坡）', ctry='新加坡', region='东南亚', ccy='SGD',
             credit=700000, grade='A', terms=60, note='旗舰经销，账期60天'),
 'D04': dict(name='Manila Kids Hub（菲律宾）', ctry='菲律宾', region='东南亚', ccy='USD',
             credit=500000, grade='B', terms=60, note='美元结算，账期60天'),
 'D05': dict(name='AllBest Baby Co.（美国）', ctry='美国', region='欧美', ccy='USD',
             credit=1200000, grade='A', terms=45, note='北美总代，账期45天'),
 'D06': dict(name='NordKind GmbH（德国）', ctry='德国', region='欧美', ccy='EUR',
             credit=900000, grade='B+', terms=60, note='欧盟总代，账期60天'),
 'D07': dict(name='Lumière Bébé SARL（法国）', ctry='法国', region='欧美', ccy='EUR',
             credit=600000, grade='A', terms=60, note='西欧经销，账期60天'),
 'D08': dict(name='清迈童乐商贸（泰国）', ctry='泰国', region='东南亚', ccy='THB',
             credit=400000, grade='C', terms=60, note='二级分销，账期60天，历史回款波动'),
 'D09': dict(name='Saigon Kids Trading（越南）', ctry='越南', region='东南亚', ccy='USD',
             credit=300000, grade='D', terms=60, note='美元结算，账期60天，已列违约观察'),
}

# ============================================================
# 应收发票台账（12张）：(发票号, 分销商, 币种, 金额FCY, 账面汇率, 开票日, 到期日, PO号)
# 账面汇率=开票日记账汇率（FCY→CNY）
# ============================================================
INV = [
 ('INV-2505-009', 'D09', 'USD', 18750.0,  7.080, '2025-05-08', '2025-07-07', 'PO-2025-041'),
 ('INV-2506-008', 'D08', 'THB', 920000.0, 0.195, '2025-06-10', '2025-08-09', 'PO-2025-063'),
 ('INV-2510-001', 'D01', 'THB', 1860000.0,0.198, '2025-10-08', '2025-12-07', 'PO-2025-118'),
 ('INV-2510-004', 'D04', 'USD', 42800.0,   7.120, '2025-10-20', '2025-12-19', 'PO-2025-121'),
 ('INV-2511-002', 'D02', 'MYR', 245000.0,  1.520, '2025-11-05', '2026-01-04', 'PO-2025-135'),
 ('INV-2511-003', 'D03', 'SGD', 58500.0,   5.280, '2025-11-12', '2026-01-11', 'PO-2025-140'),
 ('INV-2511-005', 'D05', 'USD', 96500.0,   7.150, '2025-11-15', '2026-01-14', 'PO-2025-142'),
 ('INV-2512-006', 'D06', 'EUR', 38200.0,   7.850, '2025-12-02', '2026-01-31', 'PO-2025-158'),
 ('INV-2512-007', 'D07', 'EUR', 21600.0,   7.820, '2025-12-18', '2026-02-16', 'PO-2025-166'),
 ('INV-2512-010', 'D05', 'USD', 54300.0,   7.160, '2025-12-28', '2026-02-26', 'PO-2025-171'),
 ('INV-2512-011', 'D06', 'EUR', 12400.0,   7.860, '2025-11-26', '2026-01-25', 'PO-2025-149'),
 ('INV-2512-012', 'D02', 'MYR', 88000.0,   1.525, '2025-11-22', '2026-01-21', 'PO-2025-146'),
]
INVMAP = {i[0]: dict(no=i[0], dist=i[1], ccy=i[2], amt=i[3], rb=i[4],
                    inv=i[5], due=i[6], po=i[7]) for i in INV}
assert len(INV) == 12

# ============================================================
# 外币到账明细（14笔）：(到账号, 到账日, 分销商, 币种, 渠道, 到账总额FCY(gross), 实际结汇汇率, 流水号, 附言, {发票:核销FCY})
# 手续费=渠道费率×gross+固定费（附件03费率表），净到账= gross−fee，现金CNY=net×实际汇率
# alloc为空→预收挂账（无票到账）
# ============================================================
RCP = [
 ('R-20251120-01', '2025-11-20', 'D01', 'THB', 'SWIFT',    1860000.0, 0.2010, 'BNK-TH-8841207', 'INV-2510-001 货款全额', {'INV-2510-001': 1860000.0}),
 ('R-20251210-02', '2025-12-10', 'D02', 'MYR', 'PAYONEER',  122500.0,  1.5500, 'PYR-MY-5520318', 'INV-2511-002 50%首付', {'INV-2511-002': 122500.0}),
 ('R-20251228-03', '2025-12-28', 'D02', 'MYR', 'SWIFT',     122500.0,  1.5450, 'BNK-MY-9011442', 'INV-2511-002 尾款50%', {'INV-2511-002': 122500.0}),
 ('R-20260105-04', '2026-01-05', 'D03', 'SGD', 'PAYONEER',   58500.0,   5.3100, 'PYR-SG-7712085', 'INV-2511-003 货款全额', {'INV-2511-003': 58500.0}),
 ('R-20251205-05', '2025-12-05', 'D04', 'USD', 'SWIFT',       21400.0,   7.1800, 'BNK-US-3301876', 'INV-2510-004 50%首付', {'INV-2510-004': 21400.0}),
 ('R-20260115-06', '2026-01-15', 'D04', 'USD', 'SWIFT',       21400.0,   7.0900, 'BNK-US-3310924', 'INV-2510-004 尾款50%', {'INV-2510-004': 21400.0}),
 ('R-20260108-07', '2026-01-08', 'D05', 'USD', 'PAYONEER',   120000.0,   7.2000, 'PYR-US-4417302', 'INV-2511-005+INV-2512-010 合并付款', {'INV-2511-005': 96500.0, 'INV-2512-010': 23500.0}),
 ('R-20260126-08', '2026-01-26', 'D05', 'USD', 'SWIFT',       30800.0,   7.1700, 'BNK-US-4428105', 'INV-2512-010 尾款', {'INV-2512-010': 30800.0}),
 ('R-20260112-09', '2026-01-12', 'D06', 'EUR', 'SWIFT',       38200.0,   7.7800, 'BNK-EU-6615430', 'INV-2512-006 货款全额', {'INV-2512-006': 38200.0}),
 ('R-20260118-10', '2026-01-18', 'D07', 'EUR', 'PAYONEER',    21600.0,   7.9000, 'PYR-EU-6620977', 'INV-2512-007 货款全额', {'INV-2512-007': 21600.0}),
 ('R-20250915-11', '2025-09-15', 'D08', 'THB', 'SWIFT',      460000.0,   0.1960, 'BNK-TH-7702318', 'INV-2506-008 部分回款50%', {'INV-2506-008': 460000.0}),
 ('R-20260122-12', '2026-01-22', 'D03', 'SGD', 'SWIFT',        2000.0,   5.2900, 'BNK-SG-8805641', 'PO-2026-021框架协议预付30%（发票未开）', {}),
 ('R-20260130-13', '2026-01-30', 'D06', 'EUR', 'SWIFT',       12350.0,   7.7950, 'BNK-EU-6633208', 'INV-2512-011 货款（少付50EUR尾差）', {'INV-2512-011': 12350.0}),
 ('R-20260125-14', '2026-01-25', 'D02', 'MYR', 'SWIFT',       40000.0,   1.5300, 'BNK-MY-9025873', 'INV-2512-012 部分回款', {'INV-2512-012': 40000.0}),
]
assert len(RCP) == 14

# ============================================================
# 核销计算引擎：逐笔到账 → fee/net/cash/fx；逐票发票 → paid/open/状态
# ============================================================
RDATA = []   # 每笔到账计算结果
for no, dt_, dist, ccy, ch, gross, ra, ref, memo, alloc in RCP:
    fee = fee_fcy(gross, ch, ccy)
    net = round(gross - fee, 2)
    cash = round(net * ra, 2)
    feecny = round(fee * ra, 2)
    assert abs(sum(alloc.values()) - gross) < 0.01 or not alloc, f'{no} alloc!=gross'
    alist = []
    fx_tot = 0.0
    ar_relief = 0.0
    for inv_no, fcy in alloc.items():
        inv = INVMAP[inv_no]
        assert inv['ccy'] == ccy, f'{no} ccy mismatch {inv_no}'
        fx = fcy * (ra - inv['rb'])
        fx_tot += fx
        ar_relief += fcy * inv['rb']
        alist.append((inv_no, fcy, inv['rb'], round(fx, 2), round(fcy * inv['rb'], 2)))
    RDATA.append(dict(no=no, date=dt_, dist=dist, ccy=ccy, ch=ch, chname=FEE[ch]['name'],
                      gross=gross, fee=fee, net=net, ra=ra, ref=ref, memo=memo,
                      alloc=alist, cash=cash, feecny=feecny,
                      fx=round(fx_tot, 2), ar_relief=round(ar_relief, 2),
                      status='预收挂账' if not alloc else '已核销'))
    # 恒等式：cash + fee_cny = AR_relief_cny + fx_cny（±0.05舍入）
    if alloc:
        assert abs((cash + feecny) - (ar_relief + fx_tot)) < 0.05, f'{no} identity fail'

# 发票维度聚合
IDATA = {i[0]: dict(no=i[0], dist=i[1], ccy=i[2], amt=i[3], rb=i[4], inv=i[5], due=i[6], po=i[7],
                    paid=0.0, ar_relief=0.0, fx=0.0, feecny=0.0, cash=0.0,
                    receipts=[], alloc_detail={}) for i in INV}
for r in RDATA:
    for inv_no, fcy, rb, fx, ar in r['alloc']:
        iv = IDATA[inv_no]
        iv['paid'] += fcy
        iv['ar_relief'] += ar
        iv['fx'] += fx
        iv['feecny'] += round(r['feecny'] * fcy / r['gross'], 2)
        iv['cash'] += round(r['cash'] * fcy / r['gross'], 2)
        iv['receipts'].append(r['no'])
        iv['alloc_detail'][r['no']] = round(iv['alloc_detail'].get(r['no'], 0) + fcy, 2)

# 尾差/坏账判定
for iv in IDATA.values():
    iv['open'] = round(iv['amt'] - iv['paid'], 2)
    iv['open_cny'] = round(iv['open'] * iv['rb'], 2)
    iv['booked_cny'] = round(iv['amt'] * iv['rb'], 2)
    iv['overdue'] = (CUT - dt.date.fromisoformat(iv['due'])).days
    iv['status'] = '存开'
    if iv['open'] <= 0.004:
        iv['status'] = '已结清'
    elif iv['open'] > 0:
        # 尾差判定：open≤amt*0.5% 且 open*rb≤500 → 费用化结清
        if iv['open'] <= iv['amt'] * TAIL_PCT + 1e-9 and iv['open'] * iv['rb'] <= TAIL_CNY + 1e-9:
            iv['status'] = '尾差结清'
            iv['tail_cny'] = iv['open_cny']
        elif iv['overdue'] >= BAD_DAYS:
            iv['status'] = '坏账冲销候选'
        else:
            iv['status'] = '部分核销-存开'

# 坏账冲销：仅「坏账冲销候选」且满足催收条件（附件04佐证≥3次催收）→ INV-2505-009
BADWRITEOFF = {}
for iv in IDATA.values():
    if iv['status'] == '坏账冲销候选':
        # D09 三次书面催收无果+法务评估无法收回（附件04）→ 冲销至坏账损失
        iv['status'] = '坏账冲销'
        iv['writeoff_cny'] = iv['open_cny']   # 18,750 USD × 7.08 = 132,750
        BADWRITEOFF[iv['no']] = iv['writeoff_cny']

# 币种归集：期初 + Σ净到账FCY = 期末；期末 − 30天备付 = 结汇建议
POOL = {}
for c in CCY_NAME:
    net_in = sum(r['net'] for r in RDATA if r['ccy'] == c)
    cash_cny = sum(r['cash'] for r in RDATA if r['ccy'] == c)
    feecny = sum(r['feecny'] for r in RDATA if r['ccy'] == c)
    end = round(OPENING[c] + net_in, 2)
    sug = round(max(0.0, end - FLOAT_NEED[c]), 2)
    POOL[c] = dict(opening=OPENING[c], net_in=net_in, end=end, need=FLOAT_NEED[c], suggest=sug,
                   cash_cny=cash_cny, feecny=feecny)

# 汇总指标
tot = dict(
    inv_n=len(INV), rcp_n=len(RCP),
    settled=sum(1 for v in IDATA.values() if v['status'] in ('已结清', '尾差结清')),
    badwo=len(BADWRITEOFF),
    open_inv=[v['no'] for v in IDATA.values() if v['status'] == '部分核销-存开'],
    cash_cny=round(sum(r['cash'] for r in RDATA), 2),
    feecny=round(sum(r['feecny'] for r in RDATA), 2),
    fx_gain=round(sum(r['fx'] for r in RDATA if r['fx'] > 0), 2),
    fx_loss=round(sum(-r['fx'] for r in RDATA if r['fx'] < 0), 2),
    fx_net=round(sum(r['fx'] for r in RDATA), 2),
    badwo_cny=round(sum(BADWRITEOFF.values()), 2),
    tail_cny=round(sum(v.get('tail_cny', 0) for v in IDATA.values()), 2),
    prepay=[r['no'] for r in RDATA if r['status'] == '预收挂账'],
)
tot['booked_cny'] = round(sum(v['booked_cny'] for v in IDATA.values()), 2)
tot['relieved_cny'] = round(sum(v['ar_relief'] for v in IDATA.values()), 2)
# 存开CNY仅计「部分核销-存开」发票（尾差已费用化、坏账已冲销，均不再挂账）
tot['open_cny'] = round(sum(v['open_cny'] for v in IDATA.values() if v['status'] == '部分核销-存开'), 2)
print('发票=%d 到账=%d 结清=%d(含尾差) 坏账冲销=%d 存开=%s' %
      (tot['inv_n'], tot['rcp_n'], tot['settled'], tot['badwo'], tot['open_inv']))
print('账面应收CNY=%.2f 核销结转CNY=%.2f 存开CNY=%.2f' % (tot['booked_cny'], tot['relieved_cny'], tot['open_cny']))
print('现金CNY=%.2f 手续费CNY=%.2f 汇兑收益=%.2f 汇兑损失=%.2f 净=%.2f' %
      (tot['cash_cny'], tot['feecny'], tot['fx_gain'], tot['fx_loss'], tot['fx_net']))
print('坏账冲销=%.2f 尾差费用=%.2f 预收=%s' % (tot['badwo_cny'], tot['tail_cny'], tot['prepay']))
for c in CCY_NAME:
    p = POOL[c]
    print('币种%s 期初%.2f 净到账%.2f 期末%.2f 备付%.2f 结汇建议%.2f' %
          (c, p['opening'], p['net_in'], p['end'], p['need'], p['suggest']))

# ============================================================
# 附件01 跨境应收账款台账
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '应收发票台账'
write_title(ws, '棉朵BloomBaby · 附件01 跨境应收账款台账（12张外币发票，账期60/45天，基准日%s）' % CUT.isoformat(), 11)
ws.append([])
hdr = ['发票号', '分销商', '国家/地区', '结算币种', '发票金额(FCY)', '账面汇率(FCY→CNY)',
       '账面人民币(¥)', '开票日', '到期日', '账期(天)', '采购订单']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i in INV:
    no, dist, ccy, amt, rb, d_inv, d_due, po = i
    d = DISTS[dist]
    ws.append([no, d['name'], d['ctry'], ccy, amt, rb, round(amt * rb, 2),
               d_inv, d_due, d['terms'], po])
autowidth(ws, [14, 26, 10, 10, 16, 14, 14, 12, 12, 10, 14]); wrap_all(ws, 4)
ws.append([])
ws.append(['口径', '账面汇率=开票日记账汇率（FCY→CNY，财务部开票日牌价）；账面人民币=发票金额×账面汇率；账龄自到期日起算'])

ws2 = wb.create_sheet('分销商汇总')
ws2.append(['分销商', '国家/地区', '结算币种', '授信额度(¥)', '信用等级', '账期(天)', '在册发票数', '发票金额合计(FCY)'])
style_header(ws2, 1, 8)
for did, d in DISTS.items():
    invs = [i for i in INV if i[1] == did]
    if not invs:
        continue
    ws2.append([d['name'], d['ctry'], d['ccy'], d['credit'], d['grade'], d['terms'],
                len(invs), round(sum(i[3] for i in invs), 2)])
autowidth(ws2, [26, 10, 10, 14, 10, 10, 10, 20]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_跨境应收账款台账.xlsx')); print('att01 done')

# ============================================================
# 附件02 外币到账与收款明细
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '到账明细'
write_title(ws, '棉朵BloomBaby · 附件02 外币到账与收款明细（14笔，2025-09~2026-01，银行/平台渠道）', 10)
ws.append([])
ws.append(['到账号', '到账日期', '付款方', '币种', '收款渠道', '到账总额(FCY)', '实际结汇汇率(FCY→CNY)',
           '银行/平台流水号', '付款附言', '备注'])
style_header(ws, ws.max_row, 10)
for no, dt_, dist, ccy, ch, gross, ra, ref, memo, alloc in RCP:
    note = '无票预收（发票未开）' if not alloc else '、'.join(sorted(alloc.keys()))
    ws.append([no, dt_, DISTS[dist]['name'], ccy, FEE[ch]['name'], gross, ra, ref, memo, note])
autowidth(ws, [14, 12, 26, 8, 20, 16, 18, 16, 46, 26]); wrap_all(ws, 4)

ws2 = wb.create_sheet('渠道与结汇口径')
ws2.append(['渠道', '费率口径', '固定费(FCY)', '结汇方式', '到账币种'])
style_header(ws2, 1, 5)
for ch in ('SWIFT', 'PAYONEER'):
    f = FEE[ch]
    fixed = '；'.join('%s%s' % (c, f['fixed'][c]) for c in CCY_NAME)
    ws2.append([f['name'], '到账总额×%.1f%%' % (f['rate'] * 100), fixed,
                '扣费后净额按实际结汇汇率折人民币入账', '外币'])
ws2.append([])
ws2.append(['口径项', '内容'])
for a, b in [
 ('到账总额(FCY)', '付款方汇出并经银行/平台到账的外币总额（gross），手续费从该总额中扣除'),
 ('实际结汇汇率', '我行/平台当日结汇牌价（FCY→CNY），由附件02逐笔列示，为实测值非计算值'),
 ('手续费', '渠道费率×到账总额+各币种固定费，外币扣除；费率表见附件03'),
 ('净到账', '到账总额−手续费（FCY）；折人民币=净到账×实际结汇汇率'),
 ('核销粒度', '按外币金额核销应收（RC-02）；多笔到账可核销同一发票、一笔到账可拆分核销多张发票'),
]:
    ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_外币到账与收款明细.xlsx')); print('att02 done')

# ============================================================
# 附件03 汇率费率与核销参数表
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '手续费费率表'
write_title(ws, '棉朵BloomBaby · 附件03 手续费费率表（外币扣除口径，核销基准日%s）' % CUT.isoformat(), 6)
ws.append([])
hdr = ['收款渠道', '费率', '固定费USD', '固定费EUR', '固定费THB', '固定费MYR/SGD']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for ch in ('SWIFT', 'PAYONEER'):
    f = FEE[ch]
    ws.append([f['name'], f['rate'], f['fixed']['USD'], f['fixed']['EUR'], f['fixed']['THB'],
               '%s/%s' % (f['fixed']['MYR'], f['fixed']['SGD'])])
autowidth(ws, [22, 10, 12, 12, 12, 14]); wrap_all(ws, 4)
ws.append([])
ws.append(['口径', '手续费=到账总额(FCY)×费率+币种固定费，外币口径扣除；折人民币=外币手续费×实际结汇汇率，计入财务费用-手续费'])

ws2 = wb.create_sheet('汇率与核销参数')
ws2.append(['参数项', '取值', '口径说明']); style_header(ws2, 1, 3)
for a, b, c in [
 ('账面汇率', '开票日记账汇率（FCY→CNY）', '应收挂账时的折算汇率，逐票见附件01；核销时不重估'),
 ('实际到账汇率', '银行/平台当日结汇牌价', '逐笔见附件02，为实测值'),
 ('汇兑损益口径', '核销外币额×(实际到账汇率−账面汇率)', '正值=汇兑收益（贷方）、负值=汇兑损失（借方），计入财务费用-汇兑损益'),
 ('手续费折算', '外币手续费×实际到账汇率', '计入财务费用-手续费'),
 ('尾差容差', '发票额0.5%且折合≤¥500', '核销后残留尾差在容差内→计入财务费用-核销尾差，发票视同结清'),
 ('坏账冲销条件', '逾期≥180天+≥3次书面催收无果+法务评估无法收回+财务总监审批', '冲销借：坏账损失 贷：应收账款，按账面价值（剩余FCY×账面汇率）'),
 ('核销基准日', '2026-01-31（月末）', '本月到账均纳入本期核销；基准日后到账下期处理'),
 ('币种归集备付', '30天运营备付外币需求', '期末外币余额超出备付部分建议结汇归集人民币'),
]:
    ws2.append([a, b, c])
autowidth(ws2, [18, 40, 80]); wrap_all(ws2, 3)

ws3 = wb.create_sheet('币种归集参数')
ws3.append(['币种', '币种名称', '期初外币账户余额(FCY)', '30天运营备付需求(FCY)', '结汇建议口径'])
style_header(ws3, 1, 5)
for c in CCY_NAME:
    ws3.append([c, CCY_NAME[c], OPENING[c], FLOAT_NEED[c],
                '期末余额=期初+本期净到账；期末−备付>0部分建议结汇'])
autowidth(ws3, [8, 12, 24, 24, 50]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件03_汇率费率与核销参数表.xlsx')); print('att03 done')

# ============================================================
# 附件04 分销商资信与催收记录
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '资信与账期'
write_title(ws, '棉朵BloomBaby · 附件04 分销商资信与回款记录（9家，基准日%s）' % CUT.isoformat(), 8)
ws.append([])
hdr = ['分销商编号', '分销商', '国家/地区', '结算币种', '授信额度(¥)', '信用等级',
       '账期(天)', '资信备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for did, d in DISTS.items():
    ws.append([did, d['name'], d['ctry'], d['ccy'], d['credit'], d['grade'], d['terms'], d['note']])
autowidth(ws, [10, 26, 10, 10, 14, 10, 10, 40]); wrap_all(ws, 4)

ws2 = wb.create_sheet('催收行动记录')
ws2.append(['分销商', '行动日期', '行动方式', '结果/进展', '关联发票']); style_header(ws2, 1, 5)
COLL = [
 ('D08 清迈童乐商贸', '2025-08-12', '邮件+电话首催', '未获明确还款承诺', 'INV-2506-008'),
 ('D08 清迈童乐商贸', '2025-09-20', '二次催收+分期协商', '达成分期，2025-09-15到账460,000THB（R-20250915-11）', 'INV-2506-008'),
 ('D08 清迈童乐商贸', '2025-11-28', '书面催告（第3次）', '无回复', 'INV-2506-008'),
 ('D08 清迈童乐商贸', '2025-12-30', '法务催收函', '无回复；逾期175天未达180天冲销线，列重点催收', 'INV-2506-008'),
 ('D09 Saigon Kids Trading', '2025-07-15', '邮件+电话首催', '未获还款承诺', 'INV-2505-009'),
 ('D09 Saigon Kids Trading', '2025-08-20', '二次催收', '失联，地址核查无效', 'INV-2505-009'),
 ('D09 Saigon Kids Trading', '2025-10-10', '三次书面催收+律师函', '退回/无人签收', 'INV-2505-009'),
 ('D09 Saigon Kids Trading', '2025-12-15', '法务评估', '评估无法收回，建议按坏账口径处理；逾期208天≥180天', 'INV-2505-009'),
 ('D04 Manila Kids Hub', '2025-12-25', '到期提醒', '尾款部分延迟，2026-01-15到账结清（R-20260115-06）', 'INV-2510-004'),
 ('D06 NordKind GmbH', '2026-01-30', '尾差与迟延沟通', '确认少付50EUR系四舍五入尾差；按核销规则费用化处理', 'INV-2512-011'),
 ('D02 Klang 宝贝贸易', '2026-01-25', '部分回款确认', 'INV-2512-012到账40,000MYR，余48,000MYR在途', 'INV-2512-012'),
 ('D03 Islands Baby Mart', '2026-01-22', '预收款确认', 'R-20260122-12系PO-2026-021预付30%，发票未开，挂预收账款', '—'),
]
for r in COLL:
    ws2.append(list(r))
autowidth(ws2, [24, 12, 30, 62, 20]); wrap_all(ws2, 3)

ws3 = wb.create_sheet('坏账评估口径')
ws3.append(['评估项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('冲销条件', '逾期≥180天 + ≥3次书面催收无果 + 法务评估无法收回 + 财务总监审批（附件03参数表）'),
 ('INV-2505-009', '逾期208天（2025-07-07到期），三次书面催收+律师函退回，法务评估无法收回→满足冲销条件，按账面¥132,750.00冲销坏账损失'),
 ('INV-2506-008', '逾期175天（2025-08-09到期）<180天，且2025-09仍有部分回款→未达冲销条件，列重点催收、下期复核'),
 ('边界说明', '逾期天数按核销基准日2026-01-31与到期日之差计算；部分回款不改变该发票剩余余额的账龄起算'),
]:
    ws3.append([a, b])
autowidth(ws3, [16, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件04_分销商资信与催收记录.xlsx')); print('att04 done')

# ============================================================
# 附件05 核销规则与差异处理口径
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核销规则'
write_title(ws, '棉朵BloomBaby · 附件05 核销规则与差异处理口径（RC-01~10，基准日%s）' % CUT.isoformat(), 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定/处理口径', '输出口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
 ['RC-01', '核销对象与基准', '本期对象=附件01全部12张在册外币应收发票+附件02全部14笔到账；基准日2026-01-31前到账纳入本期，之后下期', '逐票状态+逐笔去向'],
 ['RC-02', '到账-发票匹配', '按付款附言/参考号匹配发票号；匹配键=分销商+币种+发票号；同币种多票可合并付款、一票可分多笔到账', '匹配关系表'],
 ['RC-03', '一对多/多对一归集', '一笔到账可拆分核销多张发票（按附言或FIFO由旧到新）；多笔到账可核销同一发票直至结清', '分摊明细'],
 ['RC-04', '部分回款', '到账FCY<发票余额→部分核销，发票保持存开，余额继续账龄管理', '存开余额'],
 ['RC-05', '无票预收', '到账无对应发票且附言为预付款→挂预收账款（合同负债），不产生汇兑损益；待发票开立后核销', '预收挂账明细'],
 ['RC-06', '核销尾差', '核销后残留≤发票额0.5%且折合≤¥500→计入财务费用-核销尾差（按账面价值），发票视同结清', '尾差清单'],
 ['RC-07', '汇率差处理', '汇兑损益=核销外币额×(实际到账汇率−账面汇率)；正=汇兑收益、负=汇兑损失，计入财务费用-汇兑损益；预收不核销不计损益', '汇兑损益表'],
 ['RC-08', '手续费处理', '手续费=渠道费率×到账总额+固定费（外币扣除），折人民币=外币手续费×实际到账汇率，计入财务费用-手续费', '手续费明细'],
 ['RC-09', '坏账冲销', '逾期≥180天+≥3次书面催收无果+法务评估无法收回+财务总监审批→按账面价值（剩余FCY×账面汇率）冲销坏账损失', '冲销判定书'],
 ['RC-10', '币种归集', '期末外币余额=期初余额+本期净到账(FCY)；超出30天运营备付需求部分建议结汇归集人民币；预收款计入对应币种余额', '币种余额表'],
]:
    ws.append(r)
autowidth(ws, [10, 20, 96, 20]); wrap_all(ws, 4)

ws2 = wb.create_sheet('形态判例对照')
ws2.append(['核销形态', '判定', '本期实例', '处理']); style_header(ws2, 1, 4)
_r07a = {a[0]: a[1] for a in next(r for r in RDATA if r['no'] == 'R-20260108-07')['alloc']}
_r06 = next(r for r in RDATA if r['no'] == 'R-20260115-06')
_r09 = next(r for r in RDATA if r['no'] == 'R-20260112-09')
for a, b, c, d in [
 ('一对一全额', '到账FCY=发票金额', 'INV-2510-001/INV-2511-003/INV-2512-006/INV-2512-007', '直接核销结清'),
 ('多对一', '多笔到账核销同一发票', 'INV-2511-002（R02+R03）、INV-2510-004（R05+R06）、INV-2512-010（R07+R08）', '逐笔累加至结清'),
 ('一对多', '一笔到账拆分核销多票', 'R-20260108-07→INV-2511-005 %.0fUSD+INV-2512-010 %.0fUSD' % (_r07a['INV-2511-005'], _r07a['INV-2512-010']), '按附言拆分，分别计汇率差'),
 ('部分回款', '到账FCY<发票余额', 'INV-2506-008（余%.0fTHB）、INV-2512-012（余%.0fMYR）' % (
     IDATA['INV-2506-008']['open'], IDATA['INV-2512-012']['open']), '存开续管'),
 ('无票预收', '到账无发票可配', 'R-20260122-12 SGD 2,000（PO-2026-021预付）', '挂预收账款'),
 ('核销尾差', '残留≤0.5%且≤¥500', 'INV-2512-011余%.0fEUR=¥%.2f' % (IDATA['INV-2512-011']['open'], IDATA['INV-2512-011']['tail_cny']), '费用化结清'),
 ('坏账冲销', '逾期≥180天+催收无果', 'INV-2505-009余%.0fUSD=¥%.2f' % (IDATA['INV-2505-009']['open'], IDATA['INV-2505-009']['writeoff_cny']), '冲销坏账损失'),
 ('汇兑双向', '实际汇率高于/低于账面', 'R-20260115-06 USD %.2f<%.2f损失¥%.2f；R-20260112-09 EUR %.2f<%.2f损失¥%.2f' % (
     _r06['ra'], INVMAP['INV-2510-004']['rb'], -_r06['fx'], _r09['ra'], INVMAP['INV-2512-006']['rb'], -_r09['fx']), '分别计收益/损失'),
]:
    ws2.append([a, b, c, d])
autowidth(ws2, [14, 22, 66, 30]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, '附件05_核销规则与差异处理口径.xlsx')); print('att05 done')

# ============================================================
# deliverable《跨境回款核销台账.xlsx》（7 sheets）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核销总览'
write_title(ws, '棉朵BloomBaby · 跨境回款核销台账 · 核销总览（基准日%s · 规则依据RC-01~10）' % CUT.isoformat(), 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
_st_cnt = {}
for _v in IDATA.values():
    _st_cnt[_v['status']] = _st_cnt.get(_v['status'], 0) + 1
for a, b, c, d in [
 ['核销对象', '应收发票12张（USD/EUR/THB/MYR/SGD五币种）+到账14笔', '附件01/02；RC-01', '分销商9家'],
 ['发票状态', '已结清%d + 尾差结清%d + 坏账冲销%d + 部分存开%d（分母=12）' % (
     _st_cnt.get('已结清', 0), _st_cnt.get('尾差结清', 0), _st_cnt.get('坏账冲销', 0),
     _st_cnt.get('部分核销-存开', 0)), 'RC-04/06/09', 'INV-2505-009冲销；INV-2506-008/INV-2512-012存开'],
 ['到账状态', '已核销%d笔 + 预收挂账%d笔（分母=14）' % (len(RDATA) - len(tot['prepay']), len(tot['prepay'])), 'RC-05', 'R-20260122-12 SGD2,000预收'],
 ['到账现金', '折人民币合计 ¥%.2f' % tot['cash_cny'], '净到账FCY×实际结汇汇率', '不含预收对应现金的单独列示（已含）'],
 ['手续费', '折人民币合计 ¥%.2f' % tot['feecny'], '渠道费率×gross+固定费×实际汇率', '计入财务费用-手续费'],
 ['汇兑损益', '收益¥%.2f / 损失¥%.2f / 净收益¥%.2f' % (tot['fx_gain'], tot['fx_loss'], tot['fx_net']), '核销额×(实际−账面)汇率', '计入财务费用-汇兑损益'],
 ['坏账冲销', 'INV-2505-009 余%.0fUSD→¥%.2f' % (IDATA['INV-2505-009']['open'], tot['badwo_cny']),
  'RC-09；逾期%d天+3次催收+法务评估' % IDATA['INV-2505-009']['overdue'], '借坏账损失 贷应收账款'],
 ['核销尾差', 'INV-2512-011 余%.0fEUR→¥%.2f' % (IDATA['INV-2512-011']['open'], tot['tail_cny']),
  'RC-06；%.3f%%<0.5%%且<¥500' % (IDATA['INV-2512-011']['open'] / IDATA['INV-2512-011']['amt'] * 100), '计入财务费用-核销尾差'],
 ['存开余额', 'INV-2506-008余%.0fTHB(¥%.2f)；INV-2512-012余%.0fMYR(¥%.2f)' % (
     IDATA['INV-2506-008']['open'], IDATA['INV-2506-008']['open_cny'],
     IDATA['INV-2512-012']['open'], IDATA['INV-2512-012']['open_cny']),
  '账面价值=余FCY×账面汇率', '合计存开¥%.2f' % tot['open_cny']],
]:
    ws.append([a, b, c, d])
autowidth(ws, [12, 62, 40, 52]); wrap_all(ws, 4)

ws = wb.create_sheet('到账核销明细')
write_title(ws, '报告 · 逐笔到账核销明细（14笔：已核销%d+预收%d）' % (
    len(RDATA) - len(tot['prepay']), len(tot['prepay'])), 11)
ws.append([])
hdr = ['到账号', '到账日期', '付款方', '币种', '渠道', '到账总额(FCY)', '手续费(FCY)', '净到账(FCY)',
       '实际汇率', '现金(¥)', '手续费(¥)', '汇兑损益(¥)', '核销去向']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RDATA:
    dest = '预收挂账（PO-2026-021）' if r['status'] == '预收挂账' else '、'.join(
        '%s %sFCY' % (a[0], format(a[1], ',g')) for a in r['alloc'])
    ws.append([r['no'], r['date'], DISTS[r['dist']]['name'], r['ccy'], r['chname'],
               r['gross'], r['fee'], r['net'], r['ra'], r['cash'], r['feecny'], r['fx'], dest])
ws.append([])
ws.append(['合计', '', '', '', '', round(sum(r['gross'] for r in RDATA), 2), round(sum(r['fee'] for r in RDATA), 2),
           round(sum(r['net'] for r in RDATA), 2), '', tot['cash_cny'], tot['feecny'], tot['fx_net'], ''])
autowidth(ws, [14, 12, 24, 8, 20, 16, 14, 14, 10, 14, 13, 13, 52]); wrap_all(ws, 4)

ws = wb.create_sheet('发票核销状态')
write_title(ws, '报告 · 发票核销状态表（12张：结清%d/坏账冲销%d/存开%d）' % (
    _st_cnt.get('已结清', 0) + _st_cnt.get('尾差结清', 0), _st_cnt.get('坏账冲销', 0),
    _st_cnt.get('部分核销-存开', 0)), 12)
ws.append([])
hdr = ['发票号', '分销商', '币种', '发票金额(FCY)', '账面汇率', '账面人民币(¥)', '已核销(FCY)',
       '存开(FCY)', '存开账面(¥)', '汇兑损益(¥)', '核销票据', '状态/处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
def note_of(iv):
    """发票核销状态备注：数值全部取自IDATA/RDATA计算结果"""
    no = iv['no']; ad = iv['alloc_detail']
    if no == 'INV-2511-002':
        return 'R-20251210-02+R-20251228-03两笔各%.0f%%核销' % (ad['R-20251210-02'] / iv['amt'] * 100)
    if no == 'INV-2510-004':
        return 'R-20251205-05+R-20260115-06两笔各%.0f%%核销；尾款迟延已结清' % (ad['R-20251205-05'] / iv['amt'] * 100)
    if no == 'INV-2511-005':
        return 'R-20260108-07一对多拆分核销%.0f%s' % (ad['R-20260108-07'], iv['ccy'])
    if no == 'INV-2512-010':
        return 'R-20260108-07拆分%.0f+R-20260126-08尾款%.0f' % (ad['R-20260108-07'], ad['R-20260126-08'])
    if no == 'INV-2506-008':
        return 'R-20250915-11部分回款；余%.0f%s逾期%d天<%d天→未达冲销条件，列重点催收' % (
            iv['open'], iv['ccy'], iv['overdue'], BAD_DAYS)
    if no == 'INV-2505-009':
        return '无到账；逾期%d天≥%d天+三次书面催收+法务评估无法收回→坏账冲销¥%.2f' % (
            iv['overdue'], BAD_DAYS, iv['writeoff_cny'])
    if no == 'INV-2512-011':
        return 'R-20260130-13到账%.0f%s+尾差%.0f%s费用化→视同结清' % (
            iv['paid'], iv['ccy'], iv['open'], iv['ccy'])
    if no == 'INV-2512-012':
        return 'R-20260125-14部分回款%.0f%s；余%.0f%s逾期%d天在途' % (
            ad['R-20260125-14'], iv['ccy'], iv['open'], iv['ccy'], max(iv['overdue'], 0))
    return ''
for i in INV:
    iv = IDATA[i[0]]
    ws.append([iv['no'], DISTS[iv['dist']]['name'], iv['ccy'], iv['amt'], iv['rb'], iv['booked_cny'],
               iv['paid'], iv['open'], iv['open_cny'], round(iv['fx'], 2),
               '、'.join(iv['receipts']) if iv['receipts'] else '—',
               iv['status'] + '｜' + note_of(iv)])
autowidth(ws, [14, 24, 8, 15, 10, 14, 14, 14, 14, 12, 30, 60]); wrap_all(ws, 4)

ws = wb.create_sheet('汇率差与费用测算')
write_title(ws, '报告 · 汇率差与手续费测算（实际结汇汇率 vs 账面汇率，基准日%s）' % CUT.isoformat(), 8)
ws.append([])
hdr = ['币种', '到账笔数', '现金(¥)', '手续费FCY合计', '手续费(¥)', '汇兑收益(¥)', '汇兑损失(¥)', '净汇兑损益(¥)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CCY_NAME:
    rs = [r for r in RDATA if r['ccy'] == c]
    gain = round(sum(r['fx'] for r in rs if r['fx'] > 0), 2)
    loss = round(sum(-r['fx'] for r in rs if r['fx'] < 0), 2)
    ws.append([c, len(rs), round(sum(r['cash'] for r in rs), 2), round(sum(r['fee'] for r in rs), 2),
               round(sum(r['feecny'] for r in rs), 2), gain, loss, round(gain - loss, 2)])
ws.append(['合计', len(RDATA), tot['cash_cny'], round(sum(r['fee'] for r in RDATA), 2), tot['feecny'],
           tot['fx_gain'], tot['fx_loss'], tot['fx_net']])
ws.append([])
ws.append(['说明', '汇兑损益=Σ核销外币额×(实际结汇汇率−账面汇率)；手续费FCY=渠道费率×gross+固定费，折¥=FCY×实际汇率；预收款R-20260122-12不产生汇兑损益'])
autowidth(ws, [8, 10, 16, 18, 14, 14, 14, 16]); wrap_all(ws, 4)

ws = wb.create_sheet('坏账冲销判定')
write_title(ws, '报告 · 坏账冲销判定（RC-09：逾期≥180天+≥3次书面催收+法务评估+财务总监审批）', 7)
ws.append([])
hdr = ['发票号', '分销商', '币种', '发票金额(FCY)', '已核销(FCY)', '存开(FCY)', '判定/金额']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
iv = IDATA['INV-2505-009']
ws.append(['INV-2505-009', DISTS['D09']['name'], 'USD', iv['amt'], iv['paid'], iv['open'],
           '坏账冲销 ¥%.2f（账面=%.0f×%.2f；逾期%d天≥%d天；催收3次+律师函退回；法务评估无法收回）' % (
               iv['writeoff_cny'], iv['open'], iv['rb'], iv['overdue'], BAD_DAYS)])
iv = IDATA['INV-2506-008']
ws.append(['INV-2506-008', DISTS['D08']['name'], 'THB', iv['amt'], iv['paid'], iv['open'],
           '不冲销：逾期%d天<%d天且2025-09仍有部分回款；列重点催收，下期复核（存开账面¥%.2f）' % (
               iv['overdue'], BAD_DAYS, iv['open_cny'])])
iv12 = IDATA['INV-2512-012']; iv11 = IDATA['INV-2512-011']
ws.append(['其他存开', 'INV-2512-012 余%.0fMYR逾期%d天（R-20260125-14部分回款后在途）；INV-2512-011尾差%.0fEUR已费用化结清' % (
    iv12['open'], max(iv12['overdue'], 0), iv11['open']), '', '', '', '', ''])
autowidth(ws, [14, 26, 8, 15, 14, 14, 80]); wrap_all(ws, 4)

ws = wb.create_sheet('币种归集与外币余额')
write_title(ws, '报告 · 币种归集与外币余额管理（RC-10：期末=期初+净到账；超30天备付建议结汇）', 9)
ws.append([])
hdr = ['币种', '期初余额(FCY)', '本期净到账(FCY)', '期末余额(FCY)', '30天备付需求(FCY)', '结汇建议(FCY)', '本期现金(¥)', '手续费(¥)', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
NOTE_P = {'USD': '存开发票已冲销，余额均可归集', 'EUR': '全部结清',
          'THB': '存开INV-2506-008余%.0fTHB对应收款在途' % IDATA['INV-2506-008']['open'],
          'MYR': '存开INV-2512-012余%.0fMYR在途' % IDATA['INV-2512-012']['open'],
          'SGD': '含预收2,000SGD（负债性质）'}
for c in CCY_NAME:
    p = POOL[c]
    ws.append([c, p['opening'], p['net_in'], p['end'], p['need'], p['suggest'],
               p['cash_cny'], p['feecny'], NOTE_P[c]])
ws.append(['合计', round(sum(p['opening'] for p in POOL.values()), 2),
           round(sum(p['net_in'] for p in POOL.values()), 2),
           round(sum(p['end'] for p in POOL.values()), 2),
           round(sum(p['need'] for p in POOL.values()), 2),
           round(sum(p['suggest'] for p in POOL.values()), 2), tot['cash_cny'], tot['feecny'], ''])
autowidth(ws, [8, 16, 18, 16, 20, 16, 16, 13, 46]); wrap_all(ws, 4)

ws = wb.create_sheet('差异与判例说明')
write_title(ws, '报告 · 差异处理与判例说明（8项）+ 口径说明', 4)
ws.append([])
ws.append(['序号', '判例/差异项', '事实与金额', '处理口径']); style_header(ws, ws.max_row, 4)
# 判例数值全部取自计算结果（不硬编码）
_r7 = next(r for r in RDATA if r['no'] == 'R-20260108-07')
_fx_r7 = {a[0]: a[3] for a in _r7['alloc']}
_iv_tail = IDATA['INV-2512-011']; _iv_bad = IDATA['INV-2505-009']; _iv_open8 = IDATA['INV-2506-008']
_max_gain = max((r for r in RDATA if r['fx'] > 0), key=lambda r: r['fx'])
_max_loss = min((r for r in RDATA if r['fx'] < 0), key=lambda r: r['fx'])
# 最大损益笔的有效账面汇率=核销结转CNY/核销FCY（多票拆分时为加权值）
_rb_loss = round(_max_loss['ar_relief'] / sum(a[1] for a in _max_loss['alloc']), 4)
_rb_gain = round(_max_gain['ar_relief'] / sum(a[1] for a in _max_gain['alloc']), 4)
for a in [
 ('1', '一对多拆分核销', 'R-20260108-07 Payoneer到账120,000USD，附言合并付款→拆分96,500USD核销INV-2511-005+23,500USD核销INV-2512-010；两票账面汇率不同（7.15/7.16），汇率差分票计算',
  'RC-03；分票汇兑损益%.0f+%.0f=%.2f' % (_fx_r7['INV-2511-005'], _fx_r7['INV-2512-010'], sum(_fx_r7.values()))),
 ('2', '多对一分次核销', 'INV-2511-002由R02+R03两笔核销；INV-2510-004由R05+R06两笔核销；INV-2512-010由R07部分+R08尾款核销', 'RC-03/04；逐笔累加'),
 ('3', '部分回款存开', 'INV-2506-008余%.0fTHB（逾期%d天，未达%d天冲销线）；INV-2512-012余%.0fMYR（逾期%d天在途）' % (
     _iv_open8['open'], _iv_open8['overdue'], BAD_DAYS, IDATA['INV-2512-012']['open'], IDATA['INV-2512-012']['overdue']), 'RC-04；账龄续管+催收'),
 ('4', '无票预收挂账', 'R-20260122-12 SGD2,000附言PO-2026-021预付30%（发票未开）→挂预收账款，不产生汇兑损益；计入SGD币种余额', 'RC-05'),
 ('5', '核销尾差费用化', 'INV-2512-011发票%.0fEUR实收%.0fEUR，余%.0fEUR=%.3f%%<0.5%%且¥%.2f<¥500→计财务费用-核销尾差，发票结清' % (
     _iv_tail['amt'], _iv_tail['paid'], _iv_tail['open'],
     _iv_tail['open'] / _iv_tail['amt'] * 100, _iv_tail['tail_cny']), 'RC-06'),
 ('6', '坏账冲销判例', 'INV-2505-009余%.0fUSD=¥%.2f：逾期%d天≥%d天+三次书面催收+律师函退回+法务评估无法收回→冲销坏账损失' % (
     _iv_bad['open'], _iv_bad['writeoff_cny'], _iv_bad['overdue'], BAD_DAYS), 'RC-09'),
 ('7', '坏账边界判例', 'INV-2506-008余%.0fTHB=¥%.2f：逾期%d天<%d天且9月仍有回款→不冲销，列重点催收下期复核' % (
     _iv_open8['open'], _iv_open8['open_cny'], _iv_open8['overdue'], BAD_DAYS), 'RC-09阈值边界'),
 ('8', '汇率差双向', '本期汇兑收益¥%.2f/损失¥%.2f/净收益¥%.2f；单笔最大损失%s %s%+.2f（实际%.4f<账面%.4f）、最大收益%s %s%+.2f（实际%.4f>账面%.4f）' % (
     tot['fx_gain'], tot['fx_loss'], tot['fx_net'],
     _max_loss['no'], _max_loss['ccy'], _max_loss['fx'], _max_loss['ra'], _rb_loss,
     _max_gain['no'], _max_gain['ccy'], _max_gain['fx'], _max_gain['ra'], _rb_gain), 'RC-07'),
]:
    ws.append(list(a))
ws.append([])
ws.append(['口径项', '内容', '', '']); style_header(ws, ws.max_row, 4)
for a, b in [
 ('核销粒度', '外币金额核销；现金/汇率差/手续费均折人民币列报'),
 ('汇率口径', '账面=开票日记账汇率（附件01逐票）；实际=结汇牌价（附件02逐笔）'),
 ('费用口径', '手续费=渠道费率×gross+固定费（附件03），FCY×实际汇率折¥；尾差按账面价值¥%.2f费用化' % tot['tail_cny']),
 ('坏账口径', '冲销=逾期≥180天+≥3次书面催收+法务评估+财务总监审批；按账面价值入账'),
 ('币种口径', '期末=期初+净到账FCY；结汇建议=期末−30天备付（附件03参数）'),
 ('数据来源', '全部结果可由附件01~05按RC-01~10独立复算'),
]:
    ws.append([a, b, '', ''])
autowidth(ws, [7, 22, 96, 30]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '跨境回款核销台账.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    base_date=CUT.isoformat(),
    inv_n=tot['inv_n'], rcp_n=tot['rcp_n'],
    status={v['no']: v['status'] for v in IDATA.values()},
    settled=tot['settled'], badwo=tot['badwo'], open_inv=tot['open_inv'], prepay=tot['prepay'],
    booked_cny=tot['booked_cny'], relieved_cny=tot['relieved_cny'], open_cny=tot['open_cny'],
    cash_cny=tot['cash_cny'], feecny=tot['feecny'],
    fx_gain=tot['fx_gain'], fx_loss=tot['fx_loss'], fx_net=tot['fx_net'],
    badwo_cny=tot['badwo_cny'], tail_cny=tot['tail_cny'],
    per_receipt={r['no']: dict(ccy=r['ccy'], gross=r['gross'], fee=r['fee'], net=r['net'],
                               ra=r['ra'], cash=r['cash'], feecny=r['feecny'], fx=r['fx'],
                               alloc={a[0]: a[1] for a in r['alloc']}, status=r['status']) for r in RDATA},
    per_invoice={v['no']: dict(ccy=v['ccy'], amt=v['amt'], rb=v['rb'], paid=v['paid'], open=v['open'],
                                booked_cny=v['booked_cny'], open_cny=v['open_cny'],
                                fx=v['fx'], status=v['status'], overdue=v['overdue']) for v in IDATA.values()},
    pool={c: dict(POOL[c]) for c in CCY_NAME},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
