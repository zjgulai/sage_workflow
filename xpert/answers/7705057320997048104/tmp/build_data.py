#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057320997048104 · 支付对账与差错工作流/获取支付渠道账单
场景：棉朵BloomBaby 财务共享中心，2025年10月月结对账（基准日2025-11-01）。
从5大支付渠道获取结算账单，与OMS内部支付流水逐笔对账，识别金额差异/重复扣款/
渠道独有交易/逾期未结/币种错配/手续费差异，并核验账单获取完整性。
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, random
from datetime import date, timedelta
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave33'))
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave17'))
import wave17_master as M
from wave33_common import style_sheet, save_wb, usd, r2, ccy_to_usd
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

ASOF = date(2025, 11, 1)
COV_END = date(2025, 10, 31)          # 本期账单覆盖止（结算日期口径）

# ============ 渠道定义 ============
# name, ccy_set, cycle_days(T+N), fee_rate, fee_fixed(ccy), statement_coverage_end
CHANNELS = {
 'Stripe':      dict(cycle=2,  cov_end=date(2025,10,31), fee={'USD':(0.029,0.30),'EUR':(0.034,0.25)}),
 'PayPal':      dict(cycle=2,  cov_end=date(2025,10,31), fee={'USD':(0.0349,0.49)}),
 'Amazon US':   dict(cycle=15, cov_end=date(2025,10,31), fee={'USD':(0.08,0.0)}),
 'TikTok Shop': dict(cycle=15, cov_end=date(2025,10,25), fee={'USD':(0.08,0.0)}),
 'Mercado Libre':dict(cycle=7, cov_end=date(2025,10,31), fee={'MXN':(0.16,0.0)}),
}
CCY_OF = {'Stripe': ['USD','USD','USD','EUR'], 'PayPal': ['USD'], 'Amazon US': ['USD'],
          'TikTok Shop': ['USD'], 'Mercado Libre': ['MXN']}
N_PAY = {'Stripe': 40, 'PayPal': 30, 'Amazon US': 45, 'TikTok Shop': 35, 'Mercado Libre': 20}
N_REFUND = {'Stripe': 3, 'PayPal': 2, 'Amazon US': 3, 'TikTok Shop': 1, 'Mercado Libre': 1}

rng = random.Random(20251005)

def rand_amount(ccy):
    """母婴客单价：对数正态，USD $15~$280；EUR/MXN 按量级"""
    u = rng.random()
    if ccy == 'USD': return round(15 + 265 * (u ** 1.6), 2)
    if ccy == 'EUR': return round((15 + 265 * (u ** 1.6)) * 0.91, 2)
    if ccy == 'MXN': return round((15 + 265 * (u ** 1.6)) * 17.32, 2)
    return round(15 + 265 * (u ** 1.6), 2)

def pay_date_for(ch):
    """支付时间：2025-09-20~10-31，按渠道周期分布（早期单多）"""
    span = (date(2025,10,31) - date(2025,9,20)).days
    # 前60%时间权重→更多早期单
    u = rng.random() ** 0.8
    return date(2025,9,20) + timedelta(days=int(u * span))

# ============ 生成内部支付流水 ============
# dict: txn_no, order_no, channel, ccy, ttype(支付/退款), amount(原币), txn_date
PAY = []
seq = 0
for ch, n in N_PAY.items():
    for _ in range(n):
        seq += 1
        ccy = CCY_OF[ch][rng.randrange(len(CCY_OF[ch]))] if ch=='Stripe' else CCY_OF[ch][0]
        PAY.append(dict(txn_no=f'PAY-{seq:05d}', order_no=f'BB-2025-{seq:06d}',
                        channel=ch, ccy=ccy, ttype='支付',
                        amount=rand_amount(ccy), txn_date=pay_date_for(ch)))
# 退款：从已支付订单中抽取（退款日=支付日+3~20天，截断到10-31）
refund_seq = 0
for ch, n in N_REFUND.items():
    cands = [p for p in PAY if p['channel']==ch and p['ttype']=='支付']
    rng.shuffle(cands)
    for p in cands[:n]:
        refund_seq += 1
        rdate = min(p['txn_date'] + timedelta(days=rng.randint(3,20)), date(2025,10,31))
        PAY.append(dict(txn_no=f'RFN-{refund_seq:04d}', order_no=p['order_no'],
                        channel=ch, ccy=p['ccy'], ttype='退款',
                        amount=round(p['amount']*rng.choice([1.0,0.5,0.3]),2),
                        txn_date=rdate, orig=p['txn_no']))
PAY.sort(key=lambda x: (x['txn_date'], x['txn_no']))
for i,p in enumerate(PAY): p['seq']=i

# ============ 结算日与本期应结集合 ============
def settle_date(p):
    return p['txn_date'] + timedelta(days=CHANNELS[p['channel']]['cycle'])
for p in PAY:
    p['settle'] = settle_date(p)
    p['in_period'] = p['settle'] <= COV_END          # 本期应结（10月账单口径）
    p['in_transit'] = p['settle'] > COV_END          # 下期在途

# ============ 渠道账单生成 ============
# 从本期应结的内部交易生成渠道行；TikTok 截断到 cov_end=10-25
STMT = []   # dict: ch_txn, order_no, channel, ccy, ttype, gross, fee, net, settle, note
stn = 0
def ch_txn_id(ch, i):
    pre = {'Stripe':'ch_stripe','PayPal':'ch_paypal','Amazon US':'ch_amz',
           'TikTok Shop':'ch_tt','Mercado Libre':'ch_ml'}[ch]
    return f'{pre}_{i:05d}'

def fee_of(ch, ccy, gross):
    rate, fixed = CHANNELS[ch]['fee'][ccy]
    return round(gross*rate + fixed, 2)

per_ch_idx = {c:0 for c in CHANNELS}
for p in PAY:
    if not p['in_period']: continue
    ch = p['channel']
    # TikTok 缺口：settle>10-25 的交易不进账单（账单截断）
    if ch == 'TikTok Shop' and p['settle'] > CHANNELS[ch]['cov_end']:
        continue
    per_ch_idx[ch] += 1
    if p['ttype'] == '支付':
        gross = p['amount']; fee = fee_of(ch, p['ccy'], gross); net = round(gross-fee,2)
        ttype = '收款'
    else:
        gross = -p['amount']; fee = 0.0; net = -p['amount']; ttype = '退款'
    STMT.append(dict(ch_txn=ch_txn_id(ch, per_ch_idx[ch]), order_no=p['order_no'],
                     channel=ch, ccy=p['ccy'], ttype=ttype, gross=gross, fee=fee,
                     net=net, settle=p['settle'], src=p['txn_no']))

# ============ 注入差异 ============
# 1) 金额不符 3笔（渠道毛额≠内部订单额）
amt_diff_targets = []
for ch in ['Stripe','Amazon US','Mercado Libre']:
    cands = [s for s in STMT if s['channel']==ch and s['ttype']=='收款']
    amt_diff_targets.append(cands[len(cands)//2])
for s in amt_diff_targets:
    s['gross'] = round(s['gross'] + rng.choice([0.5,1.0,-0.5,2.0]),2)
    s['net'] = round(s['gross'] - s['fee'],2)
    s['note'] = '金额差异(注入)'
# 2) 手续费差异 1笔（Stripe EUR 收款，手续费多计）
fee_err = next(s for s in STMT if s['channel']=='Stripe' and s['ccy']=='EUR' and s['ttype']=='收款')
fee_err['fee'] = round(fee_err['fee'] + 1.50, 2)
fee_err['net'] = round(fee_err['gross'] - fee_err['fee'], 2)
fee_err['note'] = '手续费差异(注入)'
# 3) 币种错配 1笔（PayPal USD 收款行币种误标EUR）
ccy_err = next(s for s in STMT if s['channel']=='PayPal' and s['ttype']=='收款')
ccy_err['ccy'] = 'EUR'; ccy_err['note'] = '币种错配(注入)'
# 4) 渠道漏结 2笔（本期应结但渠道账单无记录）→ 内部有渠道无=逾期未结
miss_targets = []
for ch, ttype_want in [('Amazon US','支付'), ('PayPal','支付')]:
    cands = [p for p in PAY if p['channel']==ch and p['ttype']==ttype_want and p['in_period']]
    # 选结算日较早的（应已入账）
    cands.sort(key=lambda x: x['settle'])
    miss_targets.append(cands[2])
miss_orders = set(p['order_no'] for p in miss_targets)
STMT = [s for s in STMT if s['order_no'] not in miss_orders or s['ttype']!='收款']
# 注意：漏结只针对支付单；若该订单有退款行仍保留（不太可能，跳过检查）
# 5) 重复扣款 2笔（渠道侧同订单两笔收款）
dup_src = [s for s in STMT if s['channel']=='Stripe' and s['ttype']=='收款'][:2]
for s in dup_src:
    per_ch_idx['Stripe'] += 1
    STMT.append(dict(ch_txn=ch_txn_id('Stripe', per_ch_idx['Stripe']), order_no=s['order_no'],
                     channel='Stripe', ccy=s['ccy'], ttype='收款', gross=s['gross'],
                     fee=s['fee'], net=s['net'], settle=s['settle'], src='DUP-'+s['src'],
                     note='重复扣款(注入)'))
# 6) 渠道独有：拒付1笔 + 费用调整1笔
cb_src = next(s for s in STMT if s['channel']=='Amazon US' and s['ttype']=='收款')
per_ch_idx['Amazon US'] += 1
STMT.append(dict(ch_txn=ch_txn_id('Amazon US', per_ch_idx['Amazon US']), order_no=cb_src['order_no'],
                 channel='Amazon US', ccy='USD', ttype='拒付', gross=-cb_src['gross'],
                 fee=15.0, net=round(-cb_src['gross']-15.0,2), settle=date(2025,10,28),
                 src='CB-'+cb_src['src'], note='拒付扣款(渠道独有)'))
per_ch_idx['PayPal'] += 1
STMT.append(dict(ch_txn=ch_txn_id('PayPal', per_ch_idx['PayPal']), order_no='—',
                 channel='PayPal', ccy='USD', ttype='费用调整', gross=0.0,
                 fee=12.5, net=-12.5, settle=date(2025,10,30), src='ADJ-001',
                 note='渠道费用调整(渠道独有)'))

# ============ 对账判定 ============
# 内部本期应结交易索引：(channel, order_no, ttype映射) -> p
# 内部支付↔渠道收款；内部退款↔渠道退款
INTERNAL = {}
for p in PAY:
    if not p['in_period']: continue
    key = (p['channel'], p['order_no'], '收款' if p['ttype']=='支付' else '退款')
    INTERNAL[key] = p

# 渠道行索引
STMT_BY_KEY = {}
for s in STMT:
    STMT_BY_KEY.setdefault((s['channel'], s['order_no'], s['ttype']), []).append(s)

recon = []   # 每渠道行一条判定
used_internal = set()
for s in STMT:
    key = (s['channel'], s['order_no'], s['ttype'])
    p = INTERNAL.get(key)
    rec = dict(s=s, dtype=None, detail='')
    if s['ttype'] in ('费用调整',):
        rec['dtype'] = '渠道独有-费用调整'; rec['detail'] = '渠道侧费用调整，内部无对应交易'
    elif s.get('note') == '重复扣款(注入)':
        rec['dtype'] = '渠道独有-重复扣款'; rec['detail'] = '同订单第二笔收款，内部仅一笔支付'
    elif s['ttype'] == '拒付':
        rec['dtype'] = '渠道独有-拒付'; rec['detail'] = '渠道拒付扣回，内部无对应退款/拒付记录'
    elif p is None:
        rec['dtype'] = '渠道独有-其他'; rec['detail'] = '渠道有记录内部无对应订单'
    else:
        used_internal.add(key)
        # 金额一致性（原币）
        if s['ttype'] == '收款':
            if abs(s['gross'] - p['amount']) > 0.005:
                rec['dtype'] = '金额差异'; rec['detail'] = f"渠道毛额{s['gross']}≠内部订单额{p['amount']}"
            elif s['ccy'] != p['ccy']:
                rec['dtype'] = '币种错配'; rec['detail'] = f"渠道币种{s['ccy']}≠内部{p['ccy']}"
            else:
                # 手续费核对（费率表）
                exp_fee = fee_of(s['channel'], p['ccy'], p['amount'])
                if abs(s['fee'] - exp_fee) > 0.02:
                    rec['dtype'] = '手续费差异'; rec['detail'] = f"渠道费{s['fee']}≠费率表预期{exp_fee}"
                else:
                    rec['dtype'] = '一致'; rec['detail'] = '金额/币种/手续费核对一致'
        else:  # 退款
            if abs(-s['gross'] - p['amount']) > 0.005:
                rec['dtype'] = '金额差异'; rec['detail'] = f"渠道退款{-s['gross']}≠内部退款{p['amount']}"
            else:
                rec['dtype'] = '一致'; rec['detail'] = '退款金额一致'
    recon.append(rec)

# 内部有渠道无：本期应结但未被任何渠道行消费
missing_internal = []
for key, p in INTERNAL.items():
    if key not in used_internal:
        # TikTok 缺口：settle 在 (cov_end, COV_END] → 待账单补全
        if p['channel']=='TikTok Shop' and p['settle'] > CHANNELS['TikTok Shop']['cov_end']:
            missing_internal.append((p, '待账单补全'))
        else:
            missing_internal.append((p, '逾期未结'))

# ============ 汇总计算 ============
def net_usd(s): return ccy_to_usd(s['net'], s['ccy'])
stmt_net_usd = sum(net_usd(s) for s in STMT)
stmt_gross_usd = sum(ccy_to_usd(abs(s['gross']), s['ccy']) for s in STMT if s['ttype'] in ('收款','退款'))
stmt_fee_usd = sum(ccy_to_usd(s['fee'], s['ccy']) for s in STMT)
# 内部本期应结净额（支付−退款，原币→USD）
internal_net_usd = sum(ccy_to_usd(p['amount'] if p['ttype']=='支付' else -p['amount'], p['ccy'])
                       for p in PAY if p['in_period'])
# 预期手续费（对全部本期应结内部交易按费率表；渠道独有行无内部对应不计）
exp_fee_usd = 0.0
for p in PAY:
    if not p['in_period']: continue
    if p['ttype']=='支付':
        exp_fee_usd += ccy_to_usd(fee_of(p['channel'], p['ccy'], p['amount']), p['ccy'])
expected_net_usd = internal_net_usd - exp_fee_usd
# 在途（不参与本期）
n_transit = sum(1 for p in PAY if p['in_transit'])
transit_net_usd = sum(ccy_to_usd(p['amount'] if p['ttype']=='支付' else -p['amount'], p['ccy'])
                      for p in PAY if p['in_transit'])

# 差异统计
from collections import Counter
dt_count = Counter(r['dtype'] for r in recon)
miss_count = Counter(t for _,t in missing_internal)
n_stmt = len(STMT); n_recon = len(recon)
n_diff_rows = sum(v for k,v in dt_count.items() if k!='一致')
n_internal_period = len(INTERNAL)
n_matched = dt_count.get('一致',0)
# 待账单补全与逾期未结
n_pending = miss_count.get('待账单补全',0); n_overdue = miss_count.get('逾期未结',0)
# 净额差异分解（渠道净额USD − 预期净额USD）
net_gap = stmt_net_usd - expected_net_usd

def exp_net_usd_of(p):
    """内部交易按费率表应有净额USD（支付=金额−费；退款=−金额）"""
    if p['ttype']=='支付':
        return ccy_to_usd(p['amount'] - fee_of(p['channel'], p['ccy'], p['amount']), p['ccy'])
    return ccy_to_usd(-p['amount'], p['ccy'])

# 逐差异项USD影响（对 net_gap 的分解，符号=渠道净额−应有净额）
impacts = []
for r in recon:
    if r['dtype']=='一致': continue
    s=r['s']
    if r['dtype'].startswith('渠道独有'):
        # 渠道独有：影响=渠道净额USD（本应为0）
        impacts.append((r['dtype'], round(net_usd(s),2), s['ch_txn']))
        continue
    key=(s['channel'],s['order_no'],'收款' if s['ttype']=='收款' else '退款')
    p=INTERNAL.get(key)
    if p is not None:
        # 匹配但有差异：影响=渠道净额USD−应有净额USD
        impacts.append((r['dtype'], round(net_usd(s)-exp_net_usd_of(p),2), s['ch_txn']))
    else:
        impacts.append((r['dtype'], round(net_usd(s),2), s['ch_txn']))
for p,t in missing_internal:
    # 内部有渠道无：影响=−应有净额USD
    impacts.append((t, round(-exp_net_usd_of(p),2), p['txn_no']))
impact_by_type = {}
for t,v,_ in impacts: impact_by_type[t]=round(impact_by_type.get(t,0)+v,2)
amt_gap_usd = impact_by_type.get('金额差异',0)
dup_gap_usd = impact_by_type.get('渠道独有-重复扣款',0)
cb_gap_usd = impact_by_type.get('渠道独有-拒付',0)
adj_gap_usd = impact_by_type.get('渠道独有-费用调整',0)
other_gap_usd = impact_by_type.get('渠道独有-其他',0)
overdue_gap_usd = impact_by_type.get('逾期未结',0)
pending_gap_usd = impact_by_type.get('待账单补全',0)
ccy_gap_usd = impact_by_type.get('币种错配',0)
fee_gap_usd = impact_by_type.get('手续费差异',0)
dec_sum = round(sum(v for _,v,_ in impacts),2)

# 渠道汇总
ch_summary = []
for ch in CHANNELS:
    rows = [s for s in STMT if s['channel']==ch]
    ch_summary.append(dict(channel=ch, n=len(rows),
        net_usd=round(sum(net_usd(s) for s in rows),2),
        gross_usd=round(sum(ccy_to_usd(abs(s['gross']),s['ccy']) for s in rows if s['ttype'] in ('收款','退款')),2),
        fee_usd=round(sum(ccy_to_usd(s['fee'],s['ccy']) for s in rows),2),
        n_diff=sum(1 for r in recon if r['s']['channel']==ch and r['dtype']!='一致')))

# 账单完整性
completeness = []
for ch in CHANNELS:
    cov = CHANNELS[ch]['cov_end']
    rows = [s for s in STMT if s['channel']==ch]
    settles = [s['settle'] for s in rows]
    actual_min = min(settles) if settles else None
    actual_max = max(settles) if settles else None
    # 声明笔数 = 该渠道本期应结交易数（含TikTok缺口）；实际=账单行数
    declared = sum(1 for p in PAY if p['in_period'] and p['channel']==ch)
    completeness.append(dict(channel=ch, declared=declared, actual=len(rows),
        cov_end=cov, actual_max=actual_max,
        status='完整' if cov==COV_END else '不完整(缺段)'))

derived = dict(
    n_internal_total=len(PAY), n_internal_period=n_internal_period, n_transit=n_transit,
    n_stmt=n_stmt, n_matched=n_matched, n_diff_rows=n_diff_rows,
    diff_type=dict(dt_count), miss=dict(miss_count),
    stmt_net_usd=round(stmt_net_usd,2), expected_net_usd=round(expected_net_usd,2),
    internal_net_usd=round(internal_net_usd,2), exp_fee_usd=round(exp_fee_usd,2),
    net_gap=round(net_gap,2), amt_gap=round(amt_gap_usd,2), dup_gap=round(dup_gap_usd,2),
    cb_gap=round(cb_gap_usd,2), adj_gap=round(adj_gap_usd,2), overdue_gap=round(overdue_gap_usd,2),
    ccy_gap=round(ccy_gap_usd,2), fee_gap=round(fee_gap_usd,2), pending_gap=round(pending_gap_usd,2),
    other_gap=round(other_gap_usd,2), dec_sum=dec_sum, impacts=impacts,
    transit_net_usd=round(transit_net_usd,2),
    ch_summary=ch_summary, completeness=completeness,
    recon=recon, missing=missing_internal,
)
json.dump({k:v for k,v in derived.items() if k not in ('recon','missing','ch_summary','completeness')},
          open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)
json.dump({'recon':[(r['dtype'],r['s']['ch_txn'],r['s']['order_no'],r['s']['channel'],r['s']['ttype'],
                    r['s']['ccy'],r['s']['gross'],r['s']['fee'],r['s']['net'],str(r['s']['settle']),r['detail']) for r in recon],
           'missing':[(p['txn_no'],p['order_no'],p['channel'],p['ccy'],p['ttype'],p['amount'],
                       str(p['txn_date']),str(p['settle']),t) for p,t in missing_internal],
           'ch_summary':ch_summary,'completeness':[(c['channel'],c['declared'],c['actual'],
                       str(c['cov_end']),str(c['actual_max']),c['status']) for c in completeness]},
          open(os.path.join(TMP,'derived_detail.json'),'w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 内部支付流水 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '支付流水'
hdr = ['流水号','订单号','渠道','币种','交易类型','金额(原币)','交易时间','备注']
data = []
for p in PAY:
    note = '原路退款' if p['ttype']=='退款' else '—'
    data.append([p['txn_no'], p['order_no'], p['channel'], p['ccy'], p['ttype'],
                 p['amount'], p['txn_date'].isoformat(), note])
style_sheet(ws, hdr, data, [12,15,14,6,9,12,11,10],
 f'棉朵BloomBaby · 附件01 OMS支付流水（2025-09-20~10-31，{len(PAY)}笔）',
 notes=['口径说明：①金额为原币金额；②本表为OMS支付/退款成功记录，不含渠道结算状态；③退款行关联原支付流水号见备注；④对账基准日2025-11-01，本期账单口径=结算日期2025-10-01~10-31。'])
wb.save(os.path.join(ATT,'附件01_OMS支付流水.xlsx'))

# ============ 附件02 渠道账单包（5 sheets） ============
wb = openpyxl.Workbook()
CH_LABEL = {'Stripe':'Stripe（Shopify独立站）','PayPal':'PayPal','Amazon US':'Amazon US结算',
            'TikTok Shop':'TikTok Shop US结算','Mercado Libre':'Mercado Libre墨西哥站'}
for ci,(ch,cfg) in enumerate(CHANNELS.items()):
    ws = wb.active if ci==0 else wb.create_sheet()
    ws.title = ch.replace(' ','_')[:31]
    rows = [s for s in STMT if s['channel']==ch]
    rows.sort(key=lambda x:(x['settle'],x['ch_txn']))
    # 获取记录块
    ws.cell(1,1,f'棉朵BloomBaby · 附件02 {CH_LABEL[ch]} 渠道结算账单').font = __import__('openpyxl').styles.Font(bold=True,size=13)
    declared = sum(1 for p in PAY if p['in_period'] and p['channel']==ch)
    cov = cfg['cov_end']
    info = [
        ('账单期（结算日期）', f'2025-10-01 ~ {cov.isoformat()}'),
        ('渠道后台声明笔数', declared),
        ('实际导出明细行数', len(rows)),
        ('导出净额USD', round(sum(net_usd(s) for s in rows),2)),
        ('账单获取时间', '2025-11-01 09:30（财务共享中心定时拉取）'),
        ('完整性状态', '完整' if cov==COV_END else f'不完整：明细仅覆盖至{cov.isoformat()}，缺{cov+timedelta(days=1)}~10-31结算段'),
    ]
    r=3
    for k,v in info:
        ws.cell(r,1,k).font=__import__('openpyxl').styles.Font(bold=True)
        ws.cell(r,2,v); r+=1
    r+=1
    hdr2 = ['渠道交易号','订单号','币种','交易类型','毛额(原币)','手续费(原币)','净额(原币)','结算日期','备注']
    for j,h in enumerate(hdr2,1):
        c=ws.cell(r,j,h); c.fill=__import__('wave33_common').HDR_FILL; c.font=__import__('wave33_common').HDR_FONT
    r+=1
    for s in rows:
        ws.cell(r,1,s['ch_txn']); ws.cell(r,2,s['order_no']); ws.cell(r,3,s['ccy'])
        ws.cell(r,4,s['ttype']); ws.cell(r,5,s['gross']); ws.cell(r,6,s['fee']); ws.cell(r,7,s['net'])
        ws.cell(r,8,s['settle'].isoformat()); ws.cell(r,9,s.get('note','—'))
        r+=1
    for j,w in enumerate([16,15,6,9,12,12,12,11,14],1):
        ws.column_dimensions[__import__('openpyxl').utils.get_column_letter(j)].width=w
    ws.freeze_panes=ws.cell(r-len(rows)-1,1)
wb.save(os.path.join(ATT,'附件02_支付渠道账单包.xlsx'))

# ============ 附件03 对账规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '对账规则'
hdr = ['规则编号','规则名称','口径','说明']
rules = [
 ['RC-01','匹配键','渠道账单行按（渠道+订单号+交易类型）与内部流水匹配：渠道"收款"↔内部"支付"、渠道"退款"↔内部"退款"；同一订单同一类型仅一笔有效记录','重复扣款/重复退款按渠道独有处理'],
 ['RC-02','本期应结口径','本期对账范围=内部交易中结算日期（支付/退款日+渠道结算周期）≤2025-10-31的记录；结算日期>10-31为下期在途，不参与本期对账','结算周期：Stripe/PayPal T+2、Amazon/TikTok T+15、Mercado Libre T+7'],
 ['RC-03','金额一致性','匹配行核对：渠道收款毛额=内部支付金额（原币，容差±0.005）；渠道退款额=内部退款金额；币种须一致','原币比对，不折算'],
 ['RC-04','手续费核对','收款行手续费按费率表核对：Stripe USD 2.9%+$0.30 / EUR 3.4%+€0.25；PayPal USD 3.49%+$0.49；Amazon US 8%；TikTok Shop 8%；Mercado Libre MXN 16%；容差±0.02（原币）','费率表见附件04'],
 ['RC-05','差异分类','①金额差异=匹配行毛额/退款额不一致；②币种错配=渠道币种≠内部币种；③手续费差异=实际费≠费率表预期；④渠道独有=渠道有内部无（重复扣款/拒付/费用调整/其他）；⑤逾期未结=本期应结但渠道账单无记录且非账单缺口；⑥待账单补全=渠道账单覆盖期不完整导致的缺失','六类互斥，一笔交易只归一类'],
 ['RC-06','逾期未结判定','内部本期应结交易在渠道账单中无匹配记录，且该渠道账单覆盖期完整（覆盖至10-31）→判"逾期未结"，按渠道漏结处理','TikTok账单缺口期内的缺失不适用本条'],
 ['RC-07','待账单补全','渠道账单实际覆盖止于cov_end<10-31时，结算日期在（cov_end,10-31]的内部交易无渠道记录→判"待账单补全"，不计对账差异，单列清单催渠道补发','TikTok Shop本期适用'],
 ['RC-08','净额汇总口径','渠道实际净额USD=Σ账单净额折USD（EUR×7.80÷7.10、MXN×0.41÷7.10）；内部应结净额USD=Σ本期应结（支付−退款）折USD−预期手续费USD；对账净差=渠道净额−内部应结净额，应可由差异项分解','预期手续费按RC-04费率表对本期应结内部交易计算'],
 ['RC-09','账单完整性','每渠道核对：声明覆盖期 vs 明细实际结算日期范围、渠道后台声明笔数 vs 实际导出行数；缺段或笔数不符→账单不完整，须重新拉取/联系渠道','TikTok Shop本期判定不完整'],
]
style_sheet(ws, hdr, rules, [10,16,95,45],
 '棉朵BloomBaby · 附件03 支付对账规则 RC-01~09',
 notes=['说明：①对账基准日2025-11-01，账期=结算日期2025-10-01~10-31；②"渠道独有"含重复扣款/拒付/费用调整三类典型差错；③待账单补全与逾期未结的分界=渠道账单是否完整覆盖本期。'])
wb.save(os.path.join(ATT,'附件03_支付对账规则.xlsx'))

# ============ 附件04 渠道费率与汇率 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '费率与汇率'
hdr = ['渠道','适用币种','费率','固定费','结算周期','账单覆盖期','备注']
data = [
 ['Stripe','USD','2.9%','+$0.30','T+2','2025-10-01~10-31','Shopify独立站收单'],
 ['Stripe','EUR','3.4%','+€0.25','T+2','2025-10-01~10-31','欧区卡交易'],
 ['PayPal','USD','3.49%','+$0.49','T+2','2025-10-01~10-31','独立站+B2B部分'],
 ['Amazon US','USD','8%','$0','T+15','2025-10-01~10-31','Referral费简化口径（不含FBA）'],
 ['TikTok Shop','USD','8%','$0','T+15','2025-10-01~10-31（实际缺10-26~31段）','平台佣金+支付处理合计'],
 ['Mercado Libre','MXN','16%','$0','T+7','2025-10-01~10-31','墨西哥站综合费率'],
]
style_sheet(ws, hdr, data, [14,10,8,10,10,26,32],
 '棉朵BloomBaby · 附件04 渠道费率与汇率口径',
 notes=['口径说明：①费率=渠道从毛额中扣除的比例，固定费按笔收取；②汇率锚点USD/CNY 7.10、EUR/CNY 7.80、MXN/CNY 0.41（2025-10均值）；③折USD：EUR×7.80÷7.10、MXN×0.41÷7.10、USD×1、GBP×1.27；④Amazon口径仅核对结算回款，不含FBA履约费与仓储费。'])
wb.save(os.path.join(ATT,'附件04_渠道费率与汇率口径.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '渠道对账汇总'
hdr = ['渠道','账单行数','一致行数','差异行数','渠道净额USD','内部应结净额USD参考','差异类型分布']
data = []
for cs in ch_summary:
    dist = {k:v for k,v in dt_count.items() if any(r['s']['channel']==cs['channel'] and r['dtype']==k for r in recon)}
    dist_s = '、'.join(f'{k}{v}' for k,v in dist.items() if k!='一致') or '—'
    n_ok = sum(1 for r in recon if r['s']['channel']==cs['channel'] and r['dtype']=='一致')
    data.append([cs['channel'], cs['n'], n_ok, cs['n_diff'], cs['net_usd'], '见明细', dist_s])
data.append(['合计', n_stmt, n_matched, n_diff_rows, stmt_net_usd, expected_net_usd, '—'])
style_sheet(ws, hdr, data, [14,10,10,10,14,20,40],
 '棉朵BloomBaby · 支付渠道对账差异报告（账期2025-10，基准日2025-11-01）',
 notes=['口径：渠道净额USD=Σ账单净额折USD；内部应结净额=本期应结（支付−退款）USD−预期手续费USD；差异类型分布按RC-05六类。'])
# Sheet2 差异明细
ws2 = wb.create_sheet('差异明细')
hdr2 = ['判定类别','渠道交易号','订单号','渠道','币种','交易类型','毛额','手续费','净额','结算日期','差异说明']
data2 = []
for r in recon:
    if r['dtype']=='一致': continue
    s=r['s']
    data2.append([r['dtype'], s['ch_txn'], s['order_no'], s['channel'], s['ccy'], s['ttype'],
                  s['gross'], s['fee'], s['net'], s['settle'].isoformat(), r['detail']])
for p,t in missing_internal:
    data2.append([t, '—（渠道无记录）', p['order_no'], p['channel'], p['ccy'],
                  '收款' if p['ttype']=='支付' else '退款', p['amount'], '—', '—',
                  p['settle'].isoformat(), f"支付日{p['txn_date']}+{CHANNELS[p['channel']]['cycle']}天=结算{p['settle']}；渠道账单无匹配记录"])
style_sheet(ws2, hdr2, data2, [16,16,15,14,6,9,10,9,10,11,52],
 f'对账差异明细（{len(data2)}条）',
 notes=['渠道侧差异行+内部有渠道无记录；"待账单补全"为TikTok账单缺口，"逾期未结"为渠道漏结。'])
# Sheet3 渠道汇总
ws3 = wb.create_sheet('渠道净额汇总')
hdr3 = ['渠道','账单行数','毛额USD','手续费USD','净额USD','本期应结内部笔数','在途笔数']
data3 = []
for cs in ch_summary:
    n_period = sum(1 for p in PAY if p['in_period'] and p['channel']==cs['channel'])
    n_tr = sum(1 for p in PAY if p['in_transit'] and p['channel']==cs['channel'])
    data3.append([cs['channel'], cs['n'], cs['gross_usd'], cs['fee_usd'], cs['net_usd'], n_period, n_tr])
data3.append(['合计', n_stmt, round(sum(ccy_to_usd(abs(s['gross']),s['ccy']) for s in STMT if s['ttype'] in ('收款','退款')),2),
              round(stmt_fee_usd,2), stmt_net_usd, n_internal_period, n_transit])
style_sheet(ws3, hdr3, data3, [14,10,12,12,12,16,10], '分渠道净额汇总（USD）')
# Sheet4 账单完整性核验
ws4 = wb.create_sheet('账单完整性核验')
hdr4 = ['渠道','声明覆盖期','实际明细覆盖止','声明笔数','实际行数','完整性结论','处理建议']
data4 = []
for c in completeness:
    sug = '正常对账' if c['status']=='完整' else '重新拉取账单/联系渠道补发缺口段后重对'
    data4.append([c['channel'], f"2025-10-01~{COV_END}", str(c['actual_max']),
                  c['declared'], c['actual'], c['status'], sug])
style_sheet(ws4, hdr4, data4, [14,18,16,10,10,24,40], '账单获取完整性核验',
 notes=['声明笔数=该渠道本期应结内部交易数；TikTok Shop声明覆盖至10-31但明细仅至10-25，判不完整。'])
# Sheet5 口径说明
ws5 = wb.create_sheet('口径说明')
hdr5 = ['项目','口径']
data5 = [
 ['对账范围','本期应结=结算日期≤2025-10-31的内部交易；结算日期>10-31为下期在途不参与'],
 ['匹配键','渠道+订单号+交易类型（收款↔支付、退款↔退款）'],
 ['差异六类','金额差异/币种错配/手续费差异/渠道独有（重复扣款·拒付·费用调整·其他）/逾期未结/待账单补全，互斥'],
 ['净额口径','渠道净额USD=Σ账单净额折USD；内部应结净额=本期应结（支付−退款）USD−预期手续费USD'],
 ['汇率','EUR×7.80÷7.10、MXN×0.41÷7.10（2025-10均值）'],
 ['边界案例','①TikTok账单缺10-26~31段→待账单补全不计差异；②渠道漏结2笔→逾期未结；③重复扣款/拒付/费用调整→渠道独有；④币种错配行金额仍按原币值但币种标错；⑤在途交易（结算日>10-31）下期对账'],
]
style_sheet(ws5, hdr5, data5, [16,100], '口径说明')
wb.save(os.path.join(DEL,'支付渠道对账差异报告.xlsx'))

# 打印核对
print('internal total:', len(PAY), 'period:', n_internal_period, 'transit:', n_transit)
print('stmt rows:', n_stmt, 'matched:', n_matched, 'diff rows:', n_diff_rows)
print('diff types:', dict(dt_count))
print('missing:', dict(miss_count))
print('stmt_net_usd:', round(stmt_net_usd,2), 'expected_net_usd:', round(expected_net_usd,2), 'gap:', round(net_gap,2))
print('components: amt',round(amt_gap_usd,2),'dup',round(dup_gap_usd,2),'cb',round(cb_gap_usd,2),
      'adj',round(adj_gap_usd,2),'overdue',round(overdue_gap_usd,2),'ccy',round(ccy_gap_usd,2),'fee',round(fee_gap_usd,2),'pending',round(pending_gap_usd,2))
print('ch_summary:')
for c in ch_summary: print(' ',c)
print('completeness:',[(c['channel'],c['declared'],c['actual'],c['status']) for c in completeness])
