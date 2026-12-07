#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037523145789220 核销客户回款记录（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby 财务共享中心，2026年10月国内多渠道回款核销
# （银行流水：对公转账/电汇/支票；第三方支付：支付宝/微信企业账户；现金到账）
# 核心情形：部分回款、多对一归集、一对多拆分、尾差、渠道手续费、超付、错付、预收
# 与同s3姊妹题T9（跨境外币核销）差异化：本题为人民币国内多渠道混合核销，无汇率/坏账冲销
# 样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
from datetime import date
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

PERIOD = '2026年10月'
ASOF = date(2026, 10, 31)          # 期末/账龄基准日
D0 = lambda s: date.fromisoformat(s)
M = lambda x: f'{x:,.2f}'
MI = lambda x: f'{x:,.0f}'

# ============ 1. 客户主数据（附件01引用） ============
# code: (客户名称, 客户类型, 账期/结算条款)
CUST = {
    'C01': ('华东乐购母婴连锁有限公司', 'KA经销商', '账期45天'),
    'C02': ('川渝母婴批发中心', '区域批发商', '账期30天'),
    'C03': ('棉朵BloomBaby静安旗舰店', '门店进货', '月结15天'),
    'C04': ('北方母婴商贸有限公司', 'KA经销商', '账期30天'),
    'C05': ('岭南婴童用品有限公司', '区域批发商', '账期30天'),
    'C06': ('沪上母婴批发商行', 'B端批发商', '账期15天'),
    'C07': ('中原婴童商贸有限公司', '区域批发商', '账期30天'),
    'C08': ('江南纸尿裤经销处', 'KA经销商', '账期45天'),
    'C09': ('珠江三角母婴联盟', '联盟分销', '账期30天'),
    'C10': ('齐鲁婴童用品有限公司', '区域批发商', '账期15天'),
    'C11': ('长三角仓储会员店', '仓储会员', '账期5天'),
    'C12': ('西北母婴批发商行', '区域批发商', '账期30天'),
}
CUST_ORDER = ['C01', 'C02', 'C03', 'C04', 'C05', 'C06', 'C07', 'C08', 'C09', 'C10', 'C11', 'C12']

# ============ 2. 期初未核销应收台账（附件01，30笔） ============
# (ar_id, cust, order_no, invoice_no, order_amt, prepaid, issue_date, due_date)
# ar_bal = order_amt - prepaid（应收余额口径）
AR = [
    ('AR-2026-001', 'C01', 'SO-20260812-031', 'FP-20260815-102', 86000, 0, '2026-08-15', '2026-09-29'),
    ('AR-2026-002', 'C01', 'SO-20260905-018', 'FP-20260908-055', 52400, 0, '2026-09-08', '2026-10-23'),
    ('AR-2026-003', 'C01', 'SO-20260918-007', 'FP-20260920-031', 38900, 0, '2026-09-20', '2026-11-04'),
    ('AR-2026-004', 'C02', 'SO-20260820-022', 'FP-20260821-048', 45600, 0, '2026-08-21', '2026-09-20'),
    ('AR-2026-005', 'C02', 'SO-20260910-014', 'FP-20260911-036', 29800, 0, '2026-09-11', '2026-10-11'),
    ('AR-2026-006', 'C02', 'SO-20260925-009', 'FP-20260926-014', 22500, 0, '2026-09-26', '2026-10-26'),
    ('AR-2026-007', 'C03', 'SO-20260928-004', 'FP-20260929-006', 12600, 0, '2026-09-29', '2026-10-14'),
    ('AR-2026-008', 'C04', 'SO-20260715-041', 'FP-20260716-008', 72000, 0, '2026-07-16', '2026-08-15'),
    ('AR-2026-009', 'C04', 'SO-20260908-019', 'FP-20260909-033', 58300, 0, '2026-09-09', '2026-10-09'),
    ('AR-2026-010', 'C04', 'SO-20260922-011', 'FP-20260923-029', 31700, 0, '2026-09-23', '2026-10-23'),
    ('AR-2026-011', 'C05', 'SO-20260805-033', 'FP-20260806-021', 39200, 0, '2026-08-06', '2026-09-05'),
    ('AR-2026-012', 'C05', 'SO-20260915-008', 'FP-20260916-033', 26800, 0, '2026-09-16', '2026-10-16'),
    ('AR-2026-013', 'C05', 'SO-20260929-002', 'FP-20260930-004', 18400, 0, '2026-09-30', '2026-10-30'),
    ('AR-2026-014', 'C05', 'SO-20260710-007', 'FP-20260711-019', 15600, 0, '2026-07-11', '2026-08-10'),
    ('AR-2026-015', 'C06', 'SO-20260918-015', 'FP-20260919-022', 9800, 0, '2026-09-19', '2026-10-04'),
    ('AR-2026-016', 'C06', 'SO-20260926-006', 'FP-20260927-011', 14200, 0, '2026-09-27', '2026-10-12'),
    ('AR-2026-017', 'C07', 'SO-20260818-027', 'FP-20260819-052', 48900, 0, '2026-08-19', '2026-09-18'),
    ('AR-2026-018', 'C07', 'SO-20260912-021', 'FP-20260913-047', 33600, 0, '2026-09-13', '2026-10-13'),
    ('AR-2026-019', 'C07', 'SO-20260924-010', 'FP-20260925-017', 21300, 0, '2026-09-25', '2026-10-25'),
    ('AR-2026-020', 'C07', 'SO-20260822-019', 'FP-20260823-044', 19800, 0, '2026-08-23', '2026-09-22'),
    ('AR-2026-021', 'C08', 'SO-20260902-016', 'FP-20260903-028', 94500, 0, '2026-09-03', '2026-10-18'),
    ('AR-2026-022', 'C08', 'SO-20260919-009', 'FP-20260920-019', 57200, 0, '2026-09-20', '2026-11-04'),
    ('AR-2026-023', 'C09', 'SO-20260825-014', 'FP-20260826-031', 36700, 0, '2026-08-26', '2026-09-25'),
    ('AR-2026-024', 'C09', 'SO-20260917-013', 'FP-20260918-024', 24900, 0, '2026-09-18', '2026-10-18'),
    ('AR-2026-025', 'C10', 'SO-20260921-007', 'FP-20260922-016', 11300, 0, '2026-09-22', '2026-10-07'),
    ('AR-2026-026', 'C10', 'SO-20260930-003', 'FP-20260930-021', 16800, 0, '2026-09-30', '2026-10-15'),
    ('AR-2026-027', 'C11', 'SO-20260928-006', 'FP-20260929-002', 27500, 0, '2026-09-29', '2026-10-04'),
    ('AR-2026-028', 'C11', 'SO-20260930-002', 'FP-20260930-009', 19600, 4600, '2026-09-30', '2026-10-05'),
    ('AR-2026-029', 'C12', 'SO-20260908-017', 'FP-20260909-041', 41800, 0, '2026-09-09', '2026-10-09'),
    ('AR-2026-030', 'C12', 'SO-20260926-008', 'FP-20260927-015', 28400, 0, '2026-09-27', '2026-10-27'),
]
AR_D = {r[0]: dict(ar_id=r[0], cust=r[1], order=r[2], inv=r[3], amt=r[4], prepay=r[5],
                  issue=D0(r[6]), due=D0(r[7]), bal=r[4] - r[5]) for r in AR}
assert len(AR) == 30
assert all(v['bal'] > 0 for v in AR_D.values())
# 校验到期日=开票日+账期天数
TERMS_DAYS = {'账期45天': 45, '账期30天': 30, '月结15天': 15, '账期15天': 15, '账期5天': 5}
for r in AR:
    terms = CUST[r[1]][2]
    assert (D0(r[7]) - D0(r[6])).days == TERMS_DAYS[terms], (r[0], terms)

OPEN_BAL0 = sum(v['bal'] for v in AR_D.values())          # 期初应收余额
ORDER_AMT0 = sum(v['amt'] for v in AR_D.values())          # 订单金额口径
PREPAID0 = sum(v['prepay'] for v in AR_D.values())

# ============ 3. 到账流水（附件02/03/04） ============
# 银行渠道：bank_id, date, subtype, payer, amount(=实收), memo, acct
BANK = [
    ('BK-2510-1001', '2026-10-08', '对公转账', '华东乐购母婴连锁有限公司', 86000.00, 'FP-20260815-102货款', '对公账户尾号6688'),
    ('BK-2510-1002', '2026-10-09', '对公转账', '川渝母婴批发中心', 97900.00, 'AR-2026-004/AR-2026-005/AR-2026-006三单合并货款', '对公账户尾号2210'),
    ('BK-2510-1003', '2026-10-10', '电汇', '北方母婴商贸有限公司', 40000.00, 'FP-20260716-008首期40,000', '电汇'),
    ('BK-2510-1010', '2026-10-11', '支票', '长三角仓储会员店', 27500.00, 'SO-20260928-006货款 票号JS20261011003', '支票'),
    ('BK-2510-1004', '2026-10-12', '对公转账', '江南纸尿裤经销处', 50000.00, 'SO-20260902-016首期50,000', '对公账户尾号7741'),
    ('BK-2510-1005', '2026-10-13', '对公转账', '中原婴童商贸有限公司', 48900.00, 'FP-20260819-052货款', '对公账户尾号3390'),
    ('BK-2510-1007', '2026-10-16', '电汇', '中原婴童商贸有限公司', 33580.00, 'SO-20260912-021货款(汇出行扣中间费20)', '电汇'),
    ('BK-2510-1006', '2026-10-19', '支票', '岭南婴童用品有限公司', 39200.00, 'FP-20260806-021 票号JS20261019007', '支票'),
    ('BK-2510-1008', '2026-10-21', '对公转账', '珠江三角母婴联盟', 36700.00, 'SO-20260825-014货款', '对公账户尾号8814'),
    ('BK-2510-1009', '2026-10-24', '对公转账', '华东乐购母婴连锁有限公司', 38900.00, 'SO-20260918-007货款', '对公账户尾号6688'),
    ('BK-2510-1011', '2026-10-27', '电汇', '深圳跨境贸易有限公司', 25000.00, '10月母婴货款', '电汇'),
    ('BK-2510-1012', '2026-10-31', '电汇', '西北母婴批发商行', 41800.00, 'FP-20260909-041货款', '电汇'),
]
# 第三方支付：tp_id, date, channel, payer, pay_amt(客户支付), fee, net(实收), memo
TP = [
    ('ALI-2510-2001', '2026-10-05', '支付宝企业账户', '华东乐购母婴连锁有限公司', 52400.00, 314.40, 52085.60, 'FP-20260908-055货款'),
    ('ALI-2510-2002', '2026-10-08', '支付宝企业账户', '岭南婴童用品有限公司', 26800.00, 160.80, 26639.20, 'FP-20260916-033货款'),
    ('ALI-2510-2003', '2026-10-10', '支付宝企业账户', '沪上母婴批发商行', 9800.00, 58.80, 9741.20, 'SO-20260918-015货款'),
    ('WX-2510-3005', '2026-10-11', '微信企业账户', '川渝母婴批发中心', 5000.00, 30.00, 4970.00, '10月零星补货预付款'),
    ('ALI-2510-2005', '2026-10-14', '支付宝企业账户', '北方母婴商贸有限公司', 30000.00, 180.00, 29820.00, 'FP-20260909-033部分回款'),
    ('WX-2510-3001', '2026-10-15', '微信企业账户', '江南纸尿裤经销处', 44500.00, 267.00, 44233.00, 'SO-20260902-016尾款'),
    ('ALI-2510-2006', '2026-10-16', '支付宝企业账户', '齐鲁婴童用品有限公司', 11500.00, 69.00, 11431.00, 'SO-20260921-007货款(多付200)'),
    ('WX-2510-3002', '2026-10-20', '微信企业账户', '北方母婴商贸有限公司', 31700.00, 190.20, 31509.80, 'FP-20260923-029货款'),
    ('WX-2510-3004', '2026-10-19', '微信企业账户', '长三角仓储会员店', 15000.00, 90.00, 14910.00, 'SO-20260930-002尾款(应收余额15,000)'),
    ('ALI-2510-2004', '2026-10-27', '支付宝企业账户', '北方母婴商贸有限公司', 32000.00, 192.00, 31808.00, 'FP-20260716-008尾款'),
    ('WX-2510-3003', '2026-10-29', '微信企业账户', '中原婴童商贸有限公司', 21300.00, 127.80, 21172.20, 'FP-20260925-017货款'),
]
# 现金到账：cash_id, date, payer, amount, receipt_no, handler, note
CASH = [
    ('CASH-2510-4001', '2026-10-15', '棉朵BloomBaby静安旗舰店', 12600.00, '收据LN-20261015-01', '经手人王芳/复核人陈静', '门店月结现金'),
    ('CASH-2510-4002', '2026-10-16', '齐鲁婴童用品有限公司', 16800.00, '收据LN-20261016-02', '经手人李强/复核人陈静', '现款客户现金'),
    ('CASH-2510-4003', '2026-10-23', '珠江三角母婴联盟', 24900.00, '收据LN-20261023-03', '经手人王芳/复核人陈静', '现款结算现金'),
    ('CASH-2510-4004', '2026-10-25', '杭州萧山孕婴用品店', 8000.00, '收据LN-20261025-04', '经手人李强/复核人陈静', '新客户预付款'),
]
for tp in TP:
    assert abs(tp[4] * 0.006 - tp[5]) < 0.005 or abs(tp[5] - round(tp[4] * 0.006, 2)) < 0.011, tp
    assert abs(tp[4] - tp[5] - tp[6]) < 0.005, tp

# ============ 4. 核销分配（答案逻辑：到账→应收单） ============
# rid -> [(ar_id, 核销额), ...]；空list=非核销（待查/预收）
ALLOC = {
    'BK-2510-1001': [('AR-2026-001', 86000.00)],
    'BK-2510-1002': [('AR-2026-004', 45600.00), ('AR-2026-005', 29800.00), ('AR-2026-006', 22500.00)],
    'BK-2510-1003': [('AR-2026-008', 40000.00)],
    'BK-2510-1010': [('AR-2026-027', 27500.00)],
    'BK-2510-1004': [('AR-2026-021', 50000.00)],
    'BK-2510-1005': [('AR-2026-017', 48900.00)],
    'BK-2510-1007': [('AR-2026-018', 33600.00)],   # 尾差20：到账33,580 核销33,600
    'BK-2510-1006': [('AR-2026-011', 39200.00)],
    'BK-2510-1008': [('AR-2026-023', 36700.00)],
    'BK-2510-1009': [('AR-2026-003', 38900.00)],
    'BK-2510-1011': [],                              # 待查款项
    'BK-2510-1012': [('AR-2026-029', 41800.00)],
    'ALI-2510-2001': [('AR-2026-002', 52400.00)],
    'ALI-2510-2002': [('AR-2026-012', 26800.00)],
    'ALI-2510-2003': [('AR-2026-015', 9800.00)],
    'ALI-2510-2004': [('AR-2026-008', 32000.00)],     # AR-008第二笔（一对多）
    'ALI-2510-2005': [('AR-2026-009', 30000.00)],     # 部分回款
    'ALI-2510-2006': [('AR-2026-025', 11300.00)],     # 超付200转预收
    'WX-2510-3001': [('AR-2026-021', 44500.00)],      # AR-021第二笔（一对多）
    'WX-2510-3002': [('AR-2026-010', 31700.00)],
    'WX-2510-3003': [('AR-2026-019', 21300.00)],
    'WX-2510-3004': [('AR-2026-028', 15000.00)],      # 应收余额口径（非订单19,600）
    'WX-2510-3005': [],                              # 预收款
    'CASH-2510-4001': [('AR-2026-007', 12600.00)],
    'CASH-2510-4002': [('AR-2026-026', 16800.00)],
    'CASH-2510-4003': [('AR-2026-024', 24900.00)],
    'CASH-2510-4004': [],                            # 预收款（非台账客户）
}

# 到账主记录：rid -> dict(channel大类, subtype, date, payer, 实收, 支付, fee, memo, extra)
RECEIPTS = {}
for r in BANK:
    RECEIPTS[r[0]] = dict(rid=r[0], ch='银行流水', sub=r[2], dt=D0(r[1]), payer=r[3],
                          net=r[4], pay=r[4], fee=0.0, memo=r[5], extra=r[6])
for r in TP:
    RECEIPTS[r[0]] = dict(rid=r[0], ch='第三方支付', sub=r[2], dt=D0(r[1]), payer=r[3],
                          net=r[6], pay=r[4], fee=r[5], memo=r[7], extra='')
for r in CASH:
    RECEIPTS[r[0]] = dict(rid=r[0], ch='现金到账', sub='现金', dt=D0(r[1]), payer=r[2],
                          net=r[3], pay=r[3], fee=0.0, memo=r[4] + ' ' + r[6], extra=r[5])

# 每笔到账的处理状态与差异
SPECIAL = {
    'BK-2510-1007': dict(diff_type='尾差', diff_amt=20.00, diff_note='电汇中间行扣费20元，尾差容忍±50内，订单全额核销', status='已核销(含尾差)'),
    'BK-2510-1011': dict(diff_type='错付/待查', diff_amt=25000.00, diff_note='付款人深圳跨境贸易有限公司无法匹配台账客户，暂挂待查款项', status='待查'),
    'ALI-2510-2006': dict(diff_type='超付', diff_amt=200.00, diff_note='支付11,500核销应收11,300，超付200转预收款', status='已核销(含超付)'),
    'WX-2510-3005': dict(diff_type='预收', diff_amt=5000.00, diff_note='川渝母婴支付5,000无对应未核销订单，转预收款', status='预收'),
    'CASH-2510-4004': dict(diff_type='预收', diff_amt=8000.00, diff_note='杭州萧山孕婴不在应收台账，新客户预付款转预收款', status='预收'),
}
for rid, sp in SPECIAL.items():
    RECEIPTS[rid].update(sp)
for rid in RECEIPTS:
    RECEIPTS[rid].setdefault('diff_type', '—')
    RECEIPTS[rid].setdefault('diff_amt', 0.0)
    RECEIPTS[rid].setdefault('diff_note', '')
    if rid not in SPECIAL:
        alloc_sum = sum(a[1] for a in ALLOC[rid])
        RECEIPTS[rid]['status'] = '已核销' if alloc_sum > 0 else '待查'
        # 部分核销状态：该笔到账全部分配但对应AR未清零，仍标已核销（到账维度）
# 计算每笔到账核销合计
for rid, rc in RECEIPTS.items():
    rc['wo_sum'] = sum(a[1] for a in ALLOC[rid])

# 校验：核销额合计 = 应收冲减总额
WO_TOTAL = sum(rc['wo_sum'] for rc in RECEIPTS.values())
# 应收侧核销合计（按AR聚合）
AR_WO = {aid: 0.0 for aid in AR_D}
for rid, pairs in ALLOC.items():
    for aid, amt in pairs:
        AR_WO[aid] += amt
assert abs(sum(AR_WO.values()) - WO_TOTAL) < 0.005
# 校验：每笔AR核销≤应收余额
for aid, amt in AR_WO.items():
    assert amt <= AR_D[aid]['bal'] + 0.005, (aid, amt, AR_D[aid]['bal'])

OPEN_END = {aid: AR_D[aid]['bal'] - AR_WO[aid] for aid in AR_D}   # 期末应收
assert all(v >= -0.005 for v in OPEN_END.values())
OPEN_END_TOTAL = sum(OPEN_END.values())

# 到账合计
NET_TOTAL = sum(rc['net'] for rc in RECEIPTS.values())            # 实收合计
PAY_TP_TOTAL = sum(r[4] for r in TP)                             # 三方支付金额合计
FEE_TP_TOTAL = sum(r[5] for r in TP)                              # 三方手续费合计
CH_NET = {}
for rc in RECEIPTS.values():
    CH_NET[rc['ch']] = CH_NET.get(rc['ch'], 0.0) + rc['net']
CH_CNT = {}
for rc in RECEIPTS.values():
    CH_CNT[rc['ch']] = CH_CNT.get(rc['ch'], 0) + 1

# 核销相关口径
WO_NET = sum(rc['net'] for rc in RECEIPTS.values() if rc['status'].startswith('已核销'))
FEE_WO = sum(rc['fee'] for rc in RECEIPTS.values() if rc['status'].startswith('已核销'))
TAIL = 20.00
OVERPAY = 200.00
PEND = 25000.00
PREPAY_NEW = 5000.00 + 8000.00          # 支付口径预收（超付200另计）
PREPAY_ALL = PREPAY_NEW + OVERPAY
# 勾稽：核销 = 核销相关实收 + 核销相关手续费 + 尾差 - 超付
assert abs(WO_TOTAL - (WO_NET + FEE_WO + TAIL - OVERPAY)) < 0.01, (WO_TOTAL, WO_NET, FEE_WO)
# 实收分解：实收合计 = 核销相关实收 + 待查 + 预收实收
PREPAY_NET = sum(rc['net'] for rc in RECEIPTS.values() if rc['status'] == '预收')
assert abs(NET_TOTAL - (WO_NET + PEND + PREPAY_NET)) < 0.01

# ============ 5. 账龄分桶（期末 2026-10-31，按到期日） ============
def aging(due):
    od = (ASOF - due).days
    if od <= 0:
        return '未到期', 0
    if od <= 30:
        return '逾期1-30天', od
    if od <= 60:
        return '逾期31-60天', od
    if od <= 90:
        return '逾期61-90天', od
    return '逾期90天以上', od

BUCKETS = ['未到期', '逾期1-30天', '逾期31-60天', '逾期61-90天', '逾期90天以上']
AGE_END = {b: 0.0 for b in BUCKETS}
for aid, bal in OPEN_END.items():
    if bal > 0.005:
        b, _ = aging(AR_D[aid]['due'])
        AGE_END[b] += bal
OVERDUE_END = OPEN_END_TOTAL - AGE_END['未到期']

# 期初账龄（2026-09-30 基准，仅供参考）
ASOF0 = date(2026, 9, 30)
def aging0(due):
    od = (ASOF0 - due).days
    if od <= 0:
        return '未到期'
    if od <= 30:
        return '逾期1-30天'
    if od <= 60:
        return '逾期31-60天'
    if od <= 90:
        return '逾期61-90天'
    return '逾期90天以上'
AGE0 = {b: 0.0 for b in BUCKETS}
for aid, v in AR_D.items():
    AGE0[aging0(v['due'])] += v['bal']

# 客户汇总（期末）
CUST_SUM = {}
for aid, bal in OPEN_END.items():
    c = AR_D[aid]['cust']
    CUST_SUM.setdefault(c, {'open0': 0.0, 'wo': 0.0, 'end': 0.0, 'overdue': 0.0})
    CUST_SUM[c]['open0'] += AR_D[aid]['bal']
    CUST_SUM[c]['wo'] += AR_WO[aid]
    CUST_SUM[c]['end'] += bal
for c, s in CUST_SUM.items():
    for aid, v in AR_D.items():
        if v['cust'] == c and OPEN_END[aid] > 0.005:
            b, _ = aging(v['due'])
            if b != '未到期':
                s['overdue'] += OPEN_END[aid]

print('== 核销汇总 ==')
print(f'期初应收余额 {M(OPEN_BAL0)} | 订单金额口径 {M(ORDER_AMT0)} | 已收预付 {M(PREPAID0)}')
print(f'到账{len(RECEIPTS)}笔 实收合计 {M(NET_TOTAL)} | 核销{sum(1 for r in RECEIPTS.values() if r["wo_sum"]>0)}笔 核销额 {M(WO_TOTAL)}')
print(f'期末应收 {M(OPEN_END_TOTAL)} | 核销率 {WO_TOTAL/OPEN_BAL0*100:.2f}%')
print('渠道实收:', {k: M(v) for k, v in CH_NET.items()}, '笔数:', CH_CNT)
print('账龄期末:', {k: M(v) for k, v in AGE_END.items()}, '逾期', M(OVERDUE_END))

# ============ 6. 附件01 期初未核销应收订单台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '应收明细'
write_title(ws, f'棉朵BloomBaby · 附件01 {PERIOD}期初未核销应收订单台账 · 30笔应收明细', 10)
ws.append([])
hdr = ['应收单号', '客户编码', '客户名称', '客户类型', '订单号', '发票号', '订单金额(¥)', '已收预付(¥)',
       '应收余额(¥)', '开票日', '到期日', '账期/结算']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in AR:
    v = AR_D[r[0]]
    ws.append([r[0], r[1], CUST[r[1]][0], CUST[r[1]][1], r[2], r[3], r[4], r[5], v['bal'],
               r[6], r[7], CUST[r[1]][2]])
ws.append(['合计', '', '', '', '', '', ORDER_AMT0, PREPAID0, OPEN_BAL0, '', '', ''])
autowidth(ws, [13, 9, 26, 11, 20, 18, 13, 12, 13, 11, 11, 12]); wrap_all(ws, ws.max_row - len(AR) - 1 + 1)
ws.append([])
ws.append(['口径备注', '应收余额=订单金额-已收预付；本台账为本期核销工作底稿口径（含10月新开票未结清单）；到期日=开票日+账期天数；币种均为人民币'])
style_header(ws, ws.max_row, 2); wrap_all(ws, ws.max_row)

ws2 = wb.create_sheet('客户汇总')
write_title(ws2, f'棉朵BloomBaby · 附件01 · {PERIOD}期初应收按客户汇总', 7)
ws2.append([])
hdr2 = ['客户编码', '客户名称', '客户类型', '应收笔数', '期初应收余额(¥)', '最早到期日', '账期/结算']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for c in CUST_ORDER:
    items = [v for v in AR_D.values() if v['cust'] == c]
    ws2.append([c, CUST[c][0], CUST[c][1], len(items), sum(v['bal'] for v in items),
                min(v['due'].isoformat() for v in items), CUST[c][2]])
ws2.append(['合计', '', '', len(AR), OPEN_BAL0, '', ''])
autowidth(ws2, [10, 28, 11, 10, 16, 12, 12]); wrap_all(ws2, ws2.max_row - len(CUST_ORDER) - 1 + 1)

ws3 = wb.create_sheet('账期与账龄说明')
write_title(ws3, '棉朵BloomBaby · 附件01 · 账期规则与期初账龄口径', 4)
ws3.append([])
hdr3 = ['项目', '内容', '', '']
ws3.append(hdr3); style_header(ws3, ws3.max_row, 4)
notes = [
    ['账期规则', 'KA经销商/区域批发商按开票日+账期天数计算到期日；门店进货月结15天；仓储会员账期5天；应收余额=订单金额-已收预付', '', ''],
    ['期初账龄分桶', f"以2026-09-30为基准：未到期{M(AGE0['未到期'])}、逾期1-30天{M(AGE0['逾期1-30天'])}、逾期31-60天{M(AGE0['逾期31-60天'])}、逾期61-90天{M(AGE0['逾期61-90天'])}、逾期90天以上{M(AGE0['逾期90天以上'])}", '', ''],
    ['核销口径', '核销金额=冲减应收余额（应收余额口径，非订单金额口径）；到账金额=渠道实收（第三方已扣0.6%手续费）', '', ''],
    ['币种', '全部人民币（CNY），无外币应收', '', ''],
]
for r in notes:
    ws3.append(r)
autowidth(ws3, [14, 100, 10, 10]); wrap_all(ws3, ws3.max_row - len(notes) + 1)
wb.save(os.path.join(ATT, '附件01_2026年10月期初未核销应收订单台账.xlsx')); print('att01 done')

# ============ 7. 附件02 银行流水明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '银行流水'
write_title(ws, f'棉朵BloomBaby · 附件02 {PERIOD}银行流水明细 · 对公转账/电汇/支票12笔', 8)
ws.append([])
hdr = ['流水号', '到账日期', '交易类型', '付款人户名', '金额(¥)', '用途/附言', '到账账户', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in sorted(BANK, key=lambda x: (x[1], x[0])):
    note = ''
    if r[0] == 'BK-2510-1007':
        note = '电汇中间行扣费，实收33,580'
    elif r[0] == 'BK-2510-1011':
        note = '付款人需与台账核对'
    ws.append([r[0], r[1], r[2], r[3], r[4], r[5], r[6], note])
ws.append(['合计', '', '', '', sum(r[4] for r in BANK), '', '', ''])
autowidth(ws, [14, 11, 10, 26, 13, 52, 14, 26]); wrap_all(ws, ws.max_row - len(BANK) - 1 + 1)
ws.append([])
ws.append(['口径备注', '金额=到账实收（对公/电汇/支票无手续费扣减）；电汇BK-2510-1007汇款33,600中间行扣费20实收33,580；支票按兑付到账日列示；付款人户名以银行回单为准'])
style_header(ws, ws.max_row, 2); wrap_all(ws, ws.max_row)
wb.save(os.path.join(ATT, '附件02_2026年10月银行流水明细.xlsx')); print('att02 done')

# ============ 8. 附件03 第三方支付到账明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '第三方到账'
write_title(ws, f'棉朵BloomBaby · 附件03 {PERIOD}第三方支付到账明细 · 支付宝/微信企业账户11笔', 9)
ws.append([])
hdr = ['交易单号', '结算到账日期', '支付渠道', '付款方实名', '客户支付金额(¥)', '平台手续费(¥)',
       '实收金额(¥)', '手续费率', '用途/附言']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in sorted(TP, key=lambda x: (x[1], x[0])):
    ws.append([r[0], r[1], r[2], r[3], r[4], r[5], r[6], '0.6%', r[7]])
ws.append(['合计', '', '', '', PAY_TP_TOTAL, FEE_TP_TOTAL, PAY_TP_TOTAL - FEE_TP_TOTAL, '', ''])
autowidth(ws, [16, 12, 14, 26, 15, 14, 14, 10, 46]); wrap_all(ws, ws.max_row - len(TP) - 1 + 1)
ws.append([])
ws.append(['口径备注', '客户支付金额=付款人实际支付；平台手续费=支付×0.6%（企业账户费率）；实收金额=支付-手续费，为渠道实际到账；核销时应收冲减按应收余额口径、手续费计财务费用-渠道手续费'])
style_header(ws, ws.max_row, 2); wrap_all(ws, ws.max_row)
wb.save(os.path.join(ATT, '附件03_2026年10月第三方支付到账明细.xlsx')); print('att03 done')

# ============ 9. 附件04 现金到账明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '现金到账'
write_title(ws, f'棉朵BloomBaby · 附件04 {PERIOD}现金到账明细 · 4笔', 8)
ws.append([])
hdr = ['收据号', '到账日期', '付款人', '金额(¥)', '经手人/复核人', '用途/附言', '结算方式', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in CASH:
    ws.append([r[4], r[1], r[2], r[3], r[5], r[6], '现金', '三联收据已复核' if r[3] <= 10000 else '超1万须财务复核'])
ws.append(['合计', '', '', sum(r[3] for r in CASH), '', '', '', ''])
autowidth(ws, [18, 11, 26, 13, 22, 30, 10, 18]); wrap_all(ws, ws.max_row - len(CASH) - 1 + 1)
ws.append([])
ws.append(['口径备注', '现金到账以收据三联（收据号/经手人/复核人）为准；单笔>¥10,000须财务复核；CASH-2510-4004付款人不在应收台账，按预收款处理候选'])
style_header(ws, ws.max_row, 2); wrap_all(ws, ws.max_row)
wb.save(os.path.join(ATT, '附件04_2026年10月现金到账明细.xlsx')); print('att04 done')

# ============ 10. 附件05 核销规则与判例库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核销规则'
write_title(ws, '棉朵BloomBaby · 附件05 回款核销规则库（RULE-01~08，2026年10月核销适用）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容', '对核销的要求']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
    ['RULE-01', '到账匹配优先级', '①附言/摘要中的订单号、发票号、应收单号精确匹配；②付款人户名归一化（简称/全称/曾用名）+金额匹配；③同一客户多笔未核销订单按到期日先进先出；④以上均无法匹配→暂挂「待查款项」', '匹配顺序不可颠倒；无法匹配的到账不得强行核销'],
    ['RULE-02', '尾差容忍', '|到账金额-应收金额|≤¥50或≤应收金额0.1%视为尾差；尾差在核销台账单独列示，订单按应收全额核销，尾差计入财务费用-核销尾差', '本期BK-2510-1007电汇中间行扣费20元属尾差情形'],
    ['RULE-03', '渠道手续费', '支付宝/微信企业账户按0.6%费率扣费，实收=支付-手续费；核销金额按应收余额口径冲减应收，手续费计入财务费用-渠道手续费', '核销金额≠到账实收时，差额=手续费，不得计入应收核销'],
    ['RULE-04', '多对一归集', '同一付款人单笔到账对应同一客户多张订单时，按附言列明的订单号逐单核销，核销合计=到账对应支付金额', 'BK-2510-1002为典型多对一归集'],
    ['RULE-05', '一对多拆分', '同一订单允许跨渠道、跨日多笔到账分次核销，累计核销≤应收余额；全部核销后订单清零', 'AR-2026-008/021为典型一对多拆分'],
    ['RULE-06', '部分回款', '到账<应收余额时按到账对应支付金额部分核销，剩余应收余额继续保留并按账龄管理', 'AR-2026-009部分回款后余额¥28,300保留'],
    ['RULE-07', '超付/错付/预收', '到账>对应应收→超出部分转预收款；付款人无法匹配客户或订单→暂挂待查款项；无对应未核销订单的付款→转预收款；预收款不重复核销', 'BK-2510-1011待查、WX-2510-3005与CASH-2510-4004预收'],
    ['RULE-08', '现金管理', '现金到账须收据三联（收据号/经手人/复核人）；单笔>¥10,000须财务复核；现金款项与银行/三方款项分开核销', '本期4笔现金均已三联复核'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 14, 90, 44]); wrap_all(ws, ws.max_row - len(rules) + 1)

ws2 = wb.create_sheet('历史判例')
write_title(ws2, '棉朵BloomBaby · 附件05 · 回款核销历史判例库（CASE-01~05）', 5)
ws2.append([])
hdr2 = ['判例编号', '判例主题', '情形描述', '错误做法与后果', '正确处理规则']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
cases = [
    ['CASE-01', '付款人户名简称', '客户「华东乐购母婴连锁有限公司」电汇户名写「乐购母婴连锁」', '曾因户名不完全一致挂起3天延误催收', '户名归一化后匹配，回单备注客户简称'],
    ['CASE-02', '附言旧订单号', '客户附言引用上期已结清订单号SO-20260802-005', '曾按旧订单号核销导致重复核销风险', '按该客户最近未核销订单匹配并回访客户确认'],
    ['CASE-03', '电汇中间行扣费', '客户汇款33,600中间行扣费20实收33,580', '曾按汇款金额33,600核销致银行存款差20未解释', '差额20元按尾差处理，核销33,600计尾差损益20'],
    ['CASE-04', '同名客户区分', '「沪上母婴批发」与「沪上母婴批发商行」为两个不同客户', '曾按简称合并核销错配客户', '按客户编码+银行账号尾号/税号区分，不得合并'],
    ['CASE-05', '到账日晚于到期日', '订单到期日10-09实际10-31到账（西北母婴AR-2026-029）', '曾按到期日而非到账日计算逾期天数', '按实际到账日核销，逾期天数=到账日-到期日'],
]
for r in cases:
    ws2.append(r)
autowidth(ws2, [10, 16, 52, 50, 48]); wrap_all(ws2, ws2.max_row - len(cases) + 1)

ws3 = wb.create_sheet('冗余冲突线索')
write_title(ws3, '棉朵BloomBaby · 附件05 · 核销口径冗余与冲突识别线索（预标注，待财务负责人裁决）', 5)
ws3.append([])
hdr3 = ['线索编号', '类型', '涉及口径', '线索说明', '处置建议方向']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
clues = [
    ['DUP-01', '冗余候选', '到账金额 vs 核销金额', '第三方渠道两者差0.6%手续费，银行渠道尾差时差¥20', '到账金额=实收口径、核销金额=应收冲减口径，台账双列不合并'],
    ['DUP-02', '冗余候选', '订单金额 vs 应收余额', 'AR-2026-028订单19,600已收预付4,600应收余额15,000', '核销一律按应收余额口径，订单金额仅作参考'],
    ['CONFLICT-01', '冲突候选', '付款人户名 vs 客户全称', '银行回单户名可能为简称/曾用名/集团代付', '按RULE-01归一化匹配，无法唯一确认→待查'],
    ['CONFLICT-02', '冲突候选', '支票票据日 vs 到账日', '支票票据日早于兑付到账日', '按到账日（兑付入账日）核销'],
    ['CONFLICT-03', '冲突候选', '三方交易时间 vs 结算到账时间', '第三方存在T+1结算时滞', '按结算到账日期核销，不按交易发起时间'],
    ['CONFLICT-04', '冲突候选', '现金团购/零售款 vs B端应收', '现金到账可能含非台账客户零售/团购款', '非应收台账款项转预收或零售收入口径，不核销'],
]
for r in clues:
    ws3.append(r)
autowidth(ws3, [12, 10, 36, 60, 50]); wrap_all(ws3, ws3.max_row - len(clues) + 1)
wb.save(os.path.join(ATT, '附件05_回款核销规则与判例库.xlsx')); print('att05 done')

# ============ 11. deliverable《棉朵BloomBaby2026年10月回款核销台账与未核销应收更新.xlsx》 ============
DNAME = '棉朵BloomBaby2026年10月回款核销台账与未核销应收更新.xlsx'
wb = openpyxl.Workbook()

# Sheet1 到账核销台账
ws = wb.active; ws.title = '到账核销台账'
write_title(ws, f'棉朵BloomBaby · {PERIOD}回款核销台账 · 到账核销总览（{len(RECEIPTS)}笔到账）', 12)
ws.append([])
hdr = ['到账单号', '到账日期', '渠道', '付款人', '到账金额(实收¥)', '客户支付金额(¥)', '平台手续费(¥)',
       '核销金额(¥)', '差异类型', '差异金额(¥)', '处理状态', '匹配应收单号']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for rid in sorted(RECEIPTS, key=lambda x: (RECEIPTS[x]['dt'], x)):
    rc = RECEIPTS[rid]
    ars = '、'.join(a[0] for a in ALLOC[rid]) if ALLOC[rid] else ('—' if rc['status'] != '待查' else '待查')
    if rc['status'] == '预收':
        ars = '预收款(无匹配订单)'
    ws.append([rid, rc['dt'].isoformat(), f"{rc['ch']}·{rc['sub']}", rc['payer'],
               M(rc['net']), M(rc['pay']), M(rc['fee']), M(rc['wo_sum']),
               rc['diff_type'], M(rc['diff_amt']), rc['status'], ars])
# 合计行：到账金额=实收合计；客户支付金额=银行面值+现金面值+三方支付金额
tot_pay = sum(r[4] for r in BANK) + sum(r[3] for r in CASH) + PAY_TP_TOTAL
ws.append(['合计', '', '', '', NET_TOTAL, tot_pay, FEE_TP_TOTAL, WO_TOTAL, '', '', '', ''])
autowidth(ws, [15, 11, 16, 26, 14, 15, 13, 13, 11, 12, 14, 30]); wrap_all(ws, ws.max_row - len(RECEIPTS) - 1 + 1)
ws.append([])
ws.append(['口径备注', '到账金额=渠道实收（银行/现金=面值，第三方=支付-0.6%手续费）；核销金额=应收余额口径冲减额；差异类型∈{尾差,超付,错付/待查,预收,—}；预收款不重复核销；待查款项暂挂不核销'])
style_header(ws, ws.max_row, 2); wrap_all(ws, ws.max_row)

# Sheet2 订单核销分配明细
ws2 = wb.create_sheet('订单核销分配明细')
write_title(ws2, f'棉朵BloomBaby · {PERIOD}回款核销 · 到账×应收单分配明细（{sum(len(v) for v in ALLOC.values())}对）', 9)
ws2.append([])
hdr2 = ['到账单号', '应收单号', '客户名称', '订单号', '发票号', '应收余额(¥)', '本次核销(¥)', '核销后余额(¥)', '归集类型']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
# 归集类型判定
AR_RIDS = {}
for rid, pairs in ALLOC.items():
    for aid, amt in pairs:
        AR_RIDS.setdefault(aid, []).append(rid)
def alloc_type(aid, rid):
    rids = AR_RIDS[aid]
    if len(rids) > 1:
        return '一对多拆分'
    if len(ALLOC[rid]) > 1:
        return '多对一归集'
    if AR_WO[aid] < AR_D[aid]['bal'] - 0.005:
        return '部分回款'
    return '单笔核销'
for rid in sorted(ALLOC, key=lambda x: (RECEIPTS[x]['dt'], x)):
    for aid, amt in ALLOC[rid]:
        v = AR_D[aid]
        ws2.append([rid, aid, CUST[v['cust']][0], v['order'], v['inv'], M(v['bal']), M(amt),
                    M(OPEN_END[aid]), alloc_type(aid, rid)])
ws2.append(['—', '核销应收合计', '', '', '', '', WO_TOTAL, OPEN_END_TOTAL, '本期核销冲减应收/期末应收余额'])
autowidth(ws2, [15, 13, 26, 20, 18, 14, 13, 14, 14]); wrap_all(ws2, ws2.max_row - sum(len(v) for v in ALLOC.values()) - 1 + 1)
ws2.append([])
ws2.append(['口径备注', '一对多拆分=同一应收单多笔到账分次核销；多对一归集=同一到账核销同客户多张订单；部分回款=核销<应收余额；核销后余额=期初应收余额-该应收单累计核销'])
style_header(ws2, ws2.max_row, 2); wrap_all(ws2, ws2.max_row)

# Sheet3 差异与异常款项处理
ws3 = wb.create_sheet('差异与异常款项处理')
write_title(ws3, f'棉朵BloomBaby · {PERIOD}回款核销 · 差异与异常款项处理明细', 7)
ws3.append([])
hdr3 = ['款项类型', '关联单号', '金额(¥)', '差异说明', '处理结论', '依据规则', '后续动作']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
diff_rows = [
    ['尾差', 'BK-2510-1007', 20.00, '电汇中间行扣费：客户汇33,600实收33,580，到账<应收20元',
     '按应收全额33,600核销AR-2026-018订单清零，尾差20计入财务费用-核销尾差', 'RULE-02/CASE-03', '台账单独列示尾差'],
    ['超付', 'ALI-2510-2006', 200.00, '齐鲁婴童支付11,500对应应收11,300，超付200',
     '核销应收11,300，超付200转预收款（不重复核销）', 'RULE-07', '预收款台账登记'],
    ['错付/待查', 'BK-2510-1011', 25000.00, '付款人深圳跨境贸易有限公司不在应收台账客户名单',
     '暂挂「待查款项」不核销，待财务向付款方核实抬头与订单对应关系', 'RULE-01/07', '3个工作日内核实，确认后核销或退回'],
    ['预收', 'WX-2510-3005', 5000.00, '川渝母婴支付5,000，名下应收单均已核销无对应订单',
     '转预收款，后续新订单优先冲抵', 'RULE-07', '预收款台账登记'],
    ['预收', 'CASH-2510-4004', 8000.00, '杭州萧山孕婴用品店不在应收台账（新客户）',
     '转预收款，待客户建档后结转', 'RULE-07/CONFLICT-04', '预收款台账登记+客户建档'],
    ['渠道手续费', '第三方11笔', FEE_TP_TOTAL, '支付宝/微信企业账户按0.6%扣费，支付合计差额1,680',
     '核销按应收余额口径，手续费1,680计财务费用-渠道手续费（核销相关1,650）', 'RULE-03', '计入当期费用'],
]
for r in diff_rows:
    ws3.append(r)
ws3.append(['合计', '', TAIL + OVERPAY + PEND + PREPAY_ALL + FEE_TP_TOTAL, '尾差20+超付200+待查25,000+预收13,200+手续费1,680', '', '', ''])
autowidth(ws3, [12, 18, 14, 56, 60, 16, 30]); wrap_all(ws3, ws3.max_row - len(diff_rows) - 1 + 1)
ws3.append([])
ws3.append(['勾稽验证', f'核销{M(WO_TOTAL)} = 核销相关实收{M(WO_NET)} + 核销相关手续费{M(FEE_WO)} + 尾差{M(TAIL)} - 超付{M(OVERPAY)}；实收合计{M(NET_TOTAL)} = 核销相关{M(WO_NET)} + 待查{M(PEND)} + 预收实收{M(PREPAY_NET)}', '', '', '', '', ''])
style_header(ws3, ws3.max_row, 2); wrap_all(ws3, ws3.max_row)

# Sheet4 未核销应收更新明细
ws4 = wb.create_sheet('未核销应收更新明细')
write_title(ws4, f'棉朵BloomBaby · {PERIOD}回款核销 · 未核销应收更新明细（30笔）', 11)
ws4.append([])
hdr4 = ['应收单号', '客户名称', '订单号', '发票号', '期初应收余额(¥)', '本期核销(¥)', '期末应收余额(¥)',
        '到期日', '账龄桶(10-31)', '逾期天数', '状态']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
for aid in sorted(AR_D, key=lambda x: (AR_D[x]['cust'], x)):
    v = AR_D[aid]
    b, od = aging(v['due'])
    end = OPEN_END[aid]
    st = '已清零' if end <= 0.005 else ('部分回款' if AR_WO[aid] > 0.005 else '未到账')
    ws4.append([aid, CUST[v['cust']][0], v['order'], v['inv'], M(v['bal']), M(AR_WO[aid]),
                M(end), v['due'].isoformat(), b, od if od > 0 else '—', st])
ws4.append(['合计', '', '', '', OPEN_BAL0, WO_TOTAL, OPEN_END_TOTAL, '', '', '', ''])
autowidth(ws4, [13, 26, 20, 18, 15, 13, 15, 11, 14, 10, 10]); wrap_all(ws4, ws4.max_row - len(AR_D) - 1 + 1)
ws4.append([])
ws4.append(['口径备注', '期末应收余额=期初应收余额-本期核销；账龄按到期日与2026-10-31之差分桶；逾期天数=基准日-到期日；已清零=期末余额为0'])
style_header(ws4, ws4.max_row, 2); wrap_all(ws4, ws4.max_row)

# Sheet5 客户应收汇总与账龄
ws5 = wb.create_sheet('客户应收汇总与账龄')
write_title(ws5, f'棉朵BloomBaby · {PERIOD}回款核销 · 客户应收汇总与期末账龄（12家客户）', 9)
ws5.append([])
hdr5 = ['客户编码', '客户名称', '客户类型', '期初应收(¥)', '本期核销(¥)', '期末应收(¥)', '逾期应收(¥)',
        '未到期(¥)', '逾期1-30/31-60/61-90/90+(¥)']
ws5.append(hdr5); style_header(ws5, ws5.max_row, len(hdr5))
for c in CUST_ORDER:
    s = CUST_SUM[c]
    # 分桶明细
    bdet = []
    for b in BUCKETS[1:]:
        sub = sum(OPEN_END[aid] for aid, v in AR_D.items()
                  if v['cust'] == c and OPEN_END[aid] > 0.005 and aging(v['due'])[0] == b)
        bdet.append(sub)
    un = sum(OPEN_END[aid] for aid, v in AR_D.items()
             if v['cust'] == c and OPEN_END[aid] > 0.005 and aging(v['due'])[0] == '未到期')
    ws5.append([c, CUST[c][0], CUST[c][1], M(s['open0']), M(s['wo']), M(s['end']), M(s['overdue']),
                M(un), '/'.join(M(x) for x in bdet)])
ws5.append(['合计', '', '', OPEN_BAL0, WO_TOTAL, OPEN_END_TOTAL, OVERDUE_END,
            M(AGE_END['未到期']), '/'.join(M(AGE_END[b]) for b in BUCKETS[1:])])
autowidth(ws5, [10, 28, 11, 14, 13, 14, 14, 14, 50]); wrap_all(ws5, ws5.max_row - len(CUST_ORDER) - 1 + 1)
ws5.append([])
ws5.append(['口径备注', '逾期应收=期末应收中到期日<2026-10-31部分；账龄分桶以到期日为基准；逾期率=逾期应收/期末应收'])
style_header(ws5, ws5.max_row, 2); wrap_all(ws5, ws5.max_row)

# Sheet6 核销口径与勾稽说明
ws6 = wb.create_sheet('核销口径与勾稽说明')
write_title(ws6, f'棉朵BloomBaby · {PERIOD}回款核销 · 核销口径、规则执行与勾稽验证', 4)
ws6.append([])
hdr6 = ['项目', '内容', '', '']
ws6.append(hdr6); style_header(ws6, ws6.max_row, 4)
notes6 = [
    ['核销口径', '核销金额=应收余额口径冲减额（应收余额=订单金额-已收预付）；到账金额=渠道实收（第三方=支付-0.6%手续费）；客户支付金额仅第三方渠道适用', '', ''],
    ['匹配规则执行', 'RULE-01优先级：附言订单号/发票号精确匹配27笔中24笔；BK-2510-1002多对一按附言3单归集；无匹配→BK-2510-1011待查、WX-2510-3005/CASH-2510-4004预收', '', ''],
    ['特殊情形', '尾差¥20（RULE-02电汇中间行扣费）；超付¥200转预收（RULE-07）；部分回款AR-2026-009余额28,300保留（RULE-06）；一对多AR-008/021两笔清零（RULE-05）', '', ''],
    ['勾稽验证', f"①核销{M(WO_TOTAL)} = 核销相关实收{M(WO_NET)} + 核销相关手续费{M(FEE_WO)} + 尾差{M(TAIL)} - 超付{M(OVERPAY)}；②实收合计{M(NET_TOTAL)} = 核销相关{M(WO_NET)} + 待查{M(PEND)} + 预收实收{M(PREPAY_NET)}；③期初{M(OPEN_BAL0)} - 核销{M(WO_TOTAL)} = 期末{M(OPEN_END_TOTAL)}", '', ''],
    ['账龄结果', f"期末应收{M(OPEN_END_TOTAL)}：未到期{M(AGE_END['未到期'])}、逾期1-30天{M(AGE_END['逾期1-30天'])}、逾期31-60天{M(AGE_END['逾期31-60天'])}、逾期61-90天{M(AGE_END['逾期61-90天'])}；逾期应收{M(OVERDUE_END)}、逾期率{OVERDUE_END/OPEN_END_TOTAL*100:.2f}%", '', ''],
]
for r in notes6:
    ws6.append(r)
autowidth(ws6, [14, 120, 10, 10]); wrap_all(ws6, ws6.max_row - len(notes6) + 1)
wb.save(os.path.join(DEL, DNAME)); print('deliverable done')

# ============ 12. stats.json ============
stats = dict(
    period=PERIOD, asof=ASOF.isoformat(),
    ar_count=len(AR),
    open_bal0=OPEN_BAL0, order_amt0=ORDER_AMT0, prepaid0=PREPAID0,
    open_end_total=OPEN_END_TOTAL, wo_total=WO_TOTAL,
    writeoff_rate=round(WO_TOTAL / OPEN_BAL0 * 100, 2),
    receipts_total=len(RECEIPTS),
    net_total=NET_TOTAL,
    ch_net={k: round(v, 2) for k, v in CH_NET.items()},
    ch_cnt=CH_CNT,
    tp_pay_total=PAY_TP_TOTAL, tp_fee_total=FEE_TP_TOTAL,
    wo_net=WO_NET, fee_wo=FEE_WO, tail=TAIL, overpay=OVERPAY,
    pend=PEND, prepay_new=PREPAY_ALL, prepay_net=PREPAY_NET,
    aging_end={k: round(v, 2) for k, v in AGE_END.items()},
    overdue_end=OVERDUE_END,
    overdue_rate=round(OVERDUE_END / OPEN_END_TOTAL * 100, 2),
    aging0={k: round(v, 2) for k, v in AGE0.items()},
    open_end={aid: round(v, 2) for aid, v in OPEN_END.items() if v > 0.005},
    ar_wo={aid: round(v, 2) for aid, v in AR_WO.items() if v > 0.005},
    cust_sum={c: {k: round(v, 2) for k, v in s.items()} for c, s in CUST_SUM.items()},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
