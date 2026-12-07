#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056842687090472 · 退货逆向履约工作流/识别退货收货差异
场景：棉朵BloomBaby 海外仓退货处理中心，2025-10-27~10-31 收货周（黑五前）。
对照 RMA 预期清单 vs 实收扫码清单，识别短收/多收/错件/未授权/质量异常差异。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, random
from datetime import date
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave33'))
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave17'))
import wave17_master as M
from wave33_common import style_sheet, save_wb, usd, r2, ccy_to_usd, sku_cost, sku_msrp, sku_cat1
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

ASOF = date(2025, 11, 1)
W0, W1 = date(2025, 10, 27), date(2025, 10, 31)   # 收货周

# ============ SKU 池（B2C 可退货 SKU，取自 wave17_master） ============
SKU_POOL = ['BB-1000','BB-1100','CS-200','MB-300','HT-01','NP-01',
            'NB-DB01','NB-DB02','NB-Pull','FW-80','BF-150','BF-250','FM-02',
            'SC-250','PT-03','BS-4P','CM-90','MP-60','SW-01','BS-300','CM-50',
            'TK-100','TK-Xmas','SW-60','TP-02','BB-Rain','CM-Winter']
SKU_NAME = {s[0]: s[1] for s in M.SKUS}
REASONS = ['质量问题','尺码/规格不合','发错货','不想要了','物流包装破损','效期/成分疑虑','重复下单','赠品不需要']
CHANNELS = [('Amazon US','FBA美西'),('Amazon DE','FBA欧洲'),('Amazon UK','FBA欧洲'),
            ('Shopify独立站','杭州仓'),('TikTok Shop US','FBA美西'),('Mercado Libre墨西哥','墨西哥海外仓')]

# ============ RMA 预期清单（46个RMA） ============
# (rma_seq, channel_idx, n_lines, create_day, status)
rng = random.Random(20251027)
RMA_PLAN = []
seq = 1001
chan_cycle = [0,0,0,1,2,3,4,5,0,0,1,2,0,3,4,5,0,1,2,0,0,3,4,0,5,1,2,0,0,4,3,0,5,1,0,2,0,0,3,4,1,5,0,2,0,0]
# 46个RMA：前38个计划在收货周内收货，后8个运输中（在途）
IN_TRANSIT = set(range(38, 46))          # RMA序号38~45 → 运输中无实收
TRANSIT_SEQS = {1001 + i for i in IN_TRANSIT}   # seq 1039~1046
for i, ci in enumerate(chan_cycle):
    ch, wh = CHANNELS[ci]
    n_lines = rng.choice([1,1,2,2,2,3])
    # 抽SKU（不重复）
    skus = rng.sample(SKU_POOL, n_lines)
    lines = []
    for sk in skus:
        qty = rng.choice([1,1,2,2,3,4]) if sku_cost(sk) < 30 else rng.choice([1,1,2])
        lines.append((sk, qty))
    cday = rng.randint(15, 28)           # 9-15~10-28 创建
    month = 9 if cday < 30 else 10
    status = '运输中' if i in IN_TRANSIT else rng.choice(['已签收待质检','已签收待质检','质检中'])
    RMA_PLAN.append(dict(seq=seq+i, channel=ch, wh=wh, lines=lines,
                         create=f'2025-{month:02d}-{cday:02d}', status=status,
                         reason=rng.choice(REASONS)))
RMA = {r['seq']: r for r in RMA_PLAN}
N_RMA = len(RMA_PLAN)

def rma_id(seq): return f'RMA-2025-{seq}'
def order_no(seq): return f'BB-{2025}{seq:05d}'

# ============ 注入差异（确定性设计：先生成RMA行，再从实际行中抽样注入） ============
# 重建 RMA_PLAN（上面已生成），收集可注入行：(seq, line_idx, sku, qty)
ALL_LINES = []   # (seq, sku, qty, line_idx)
for r in RMA_PLAN:
    if r['seq'] in TRANSIT_SEQS:
        continue
    for li, (sku, qty) in enumerate(r['lines']):
        ALL_LINES.append((r['seq'], sku, qty, li))
rng2 = random.Random(20251101)
pool = ALL_LINES[:]
rng2.shuffle(pool)

SHORT_RMAS   = {}   # seq -> {sku: -delta}
OVER_RMAS    = {}   # seq -> {sku: +delta}
WRONG_RMAS   = {}   # seq -> {expected_sku: wrong_sku}
QUALITY_BAD  = {}   # seq -> {sku: 'C'/'D'}
QUALITY_B    = {}   # seq -> {sku}

def take(n, exclude_seqs=None):
    """从 pool 弹出前 n 个不属于 exclude_seqs 的项（消费式，保证跨类型不重复）"""
    out = []
    keep = []
    for item in pool:
        seq = item[0]
        if len(out) < n and not (exclude_seqs and seq in exclude_seqs):
            out.append(item)
        else:
            keep.append(item)
    pool[:] = keep
    return out

# 短收6处：delta -1（其中1处-2）
for i, (seq, sku, qty, li) in enumerate(take(6)):
    d = -2 if i == 0 and qty >= 3 else -1
    SHORT_RMAS.setdefault(seq, {})[sku] = d
# 多收4处
for seq, sku, qty, li in take(4, exclude_seqs=set(SHORT_RMAS)):
    OVER_RMAS.setdefault(seq, {})[sku] = rng2.choice([1, 1, 2])
# 错件4个RMA：预期SKU被同类目错SKU替代（错SKU不在该RMA预期集合内）
CAT1_OF = {s[0]: s[2] for s in M.SKUS}
def pick_wrong(seq, exp_sku):
    r = RMA[seq]
    exp_skus = set(l[0] for l in r['lines'])
    cands = [s[0] for s in M.SKUS if s[2] == CAT1_OF[exp_sku] and s[0] != exp_sku and s[0] not in exp_skus]
    return rng2.choice(cands) if cands else None
wrong_seqs = []
for seq, sku, qty, li in take(12, exclude_seqs=set(SHORT_RMAS) | set(OVER_RMAS)):
    if len(wrong_seqs) >= 4: break
    if seq in wrong_seqs: continue
    w = pick_wrong(seq, sku)
    if w:
        WRONG_RMAS.setdefault(seq, {})[sku] = w
        wrong_seqs.append(seq)
# 质量异常：C级5处、D级3处（避开错件RMA与短收为0的行）
bad_seqs = set(SHORT_RMAS) | set(OVER_RMAS) | set(WRONG_RMAS)
qc = take(5, exclude_seqs=bad_seqs); qd = take(3, exclude_seqs=bad_seqs)
for seq, sku, qty, li in qc: QUALITY_BAD.setdefault(seq, {})[sku] = 'C'
for seq, sku, qty, li in qd: QUALITY_BAD.setdefault(seq, {})[sku] = 'D'
# B级翻新6处（正常流程）
for seq, sku, qty, li in take(6, exclude_seqs=bad_seqs | set(QUALITY_BAD)):
    QUALITY_B.setdefault(seq, {})[sku] = True

# ============ 生成实收扫码清单 ============
RECV = []   # dict: batch, rma_no, sku, qty, grade, date, operator, note
batches = [('RET-1027-A','2025-10-27','赵倩'),('RET-1028-B','2025-10-28','钱峰'),
           ('RET-1029-B','2025-10-29','孙丽'),('RET-1030-C','2025-10-30','周涛'),
           ('RET-1031-C','2025-10-31','吴敏')]
recv_idx = 0
for r in RMA_PLAN:
    seq = r['seq']
    if seq in TRANSIT_SEQS: continue
    for (sku, qty) in r['lines']:
        # 该 (rma,sku) 是否被错件替换
        replaced_by = None
        if seq in WRONG_RMAS and sku in WRONG_RMAS[seq]:
            replaced_by = WRONG_RMAS[seq][sku]
        recv_qty = qty
        if seq in SHORT_RMAS and sku in SHORT_RMAS[seq]:
            recv_qty = qty + SHORT_RMAS[seq][sku]
        if seq in OVER_RMAS and sku in OVER_RMAS[seq]:
            recv_qty = qty + OVER_RMAS[seq][sku]
        if replaced_by is not None:
            recv_qty = 0    # 预期SKU未收到（错件）
        # 拆包裹：qty>2 的行拆成两条实收记录（合计=recv_qty）
        parts = []
        if recv_qty >= 3 and rng.random() < 0.5:
            a = recv_qty - 1; parts = [(a,), (1,)]
        elif recv_qty == 0:
            parts = []
        else:
            parts = [(recv_qty,)]
        # 质检等级
        grade = 'A'
        if seq in QUALITY_B and sku in QUALITY_B[seq]: grade = 'B'
        if seq in QUALITY_BAD and sku in QUALITY_BAD[seq]: grade = QUALITY_BAD[seq][sku]
        note = ''
        if grade == 'B': note = '外观轻微磨损，需翻新'
        if grade == 'C': note = '污渍/破损不可再售'
        if grade == 'D': note = '运输破损，外箱严重压瘪'
        # 实收日期在收货周内轮转
        b = batches[(seq + recv_idx) % len(batches)]
        for (q,) in parts:
            if q <= 0: continue
            RECV.append(dict(batch=b[0], bdate=b[1], operator=b[2], rma=rma_id(seq),
                             sku=sku, qty=q, grade=grade, note=note))
            recv_idx += 1
        # 错件行：错收SKU（数量=预期行数量，模拟整包错发）
        if replaced_by is not None:
            wsku = replaced_by
            wqty = qty   # 错收数量=原预期数量（整件替换）
            wgrade = 'A'
            RECV.append(dict(batch=b[0], bdate=b[1], operator=b[2], rma=rma_id(seq),
                             sku=wsku, qty=wqty, grade=wgrade,
                             note='扫码SKU与RMA授权不符，疑似错发'))
# 未授权收货（实收RMA号在预期清单中不存在）
UNAUTH_RECV  = [   # (假RMA号, channel, [(sku,qty)], grade, batch)
    ('RMA-2025-1998', 'Amazon US', [('NB-DB02', 2), ('FW-80', 1)], 'A', 'RET-1027-A'),
    ('RMA-2025-X031', 'Shopify独立站', [('BF-150', 1)], 'A', 'RET-1029-B'),
    ('RMA-2025-1777', 'TikTok Shop US', [('TK-100', 1), ('SW-60', 1)], 'B', 'RET-1031-C'),
]
for (rma_no, ch, lines, grade, batch) in UNAUTH_RECV:
    for (sku, qty) in lines:
        b = next(b for b in batches if b[0] == batch)
        RECV.append(dict(batch=b[0], bdate=b[1], operator=b[2], rma=rma_no,
                         sku=sku, qty=qty, grade=grade, note='RMA系统查无授权记录'))
# 未授权RMA的渠道需要在备注体现 —— 无法从RECV行直接得渠道，从batch/备注推；给RECV加channel字段
CH_OF_UNAUTH = {'RMA-2025-1998':'Amazon US','RMA-2025-X031':'Shopify独立站','RMA-2025-1777':'TikTok Shop US'}
for row in RECV:
    row['channel'] = CH_OF_UNAUTH.get(row['rma'], None)  # None→按RMA查

# ============ 差异判定（与规则 RR-02 一致） ============
# 预期：(rma,sku)->qty ; 实收汇总：(rma,sku)->qty, grades分布
EXP = {}
for r in RMA_PLAN:
    for (sku, qty) in r['lines']:
        EXP[(rma_id(r['seq']), sku)] = EXP.get((rma_id(r['seq']), sku), 0) + qty

# 实收按 (rma,sku) 汇总
RCV = {}
GRADE_Q = {}   # (rma,sku,grade)->qty
for row in RECV:
    k = (row['rma'], row['sku'])
    RCV[k] = RCV.get(k, 0) + row['qty']
    gk = (row['rma'], row['sku'], row['grade'])
    GRADE_Q[gk] = GRADE_Q.get(gk, 0) + row['qty']

# 差异行计算（运输中在途RMA不参与判定，RR-08）
diff_rows = []     # 每差异行一条
TRANSIT_RMA_IDS = {rma_id(s) for s in TRANSIT_SEQS}
recv_rmas = set(k[0] for k in RCV)
exp_rmas = set(k[0] for k in EXP)
unauth_rmas = sorted(recv_rmas - exp_rmas)

# 1) 预期行判定（短收/多收/匹配）
for (rma, sku), eq in sorted(EXP.items()):
    if rma in unauth_rmas or rma in TRANSIT_RMA_IDS: continue
    rq = RCV.get((rma, sku), 0)
    if rq < eq:
        diff_rows.append(dict(rma=rma, sku=sku, exp=eq, recv=rq, dtype='短收',
                              diff=eq-rq, note='实收少于RMA授权'))
    elif rq > eq:
        diff_rows.append(dict(rma=rma, sku=sku, exp=eq, recv=rq, dtype='多收',
                              diff=rq-eq, note='实收多于RMA授权'))
# 2) 错件：实收(rma,sku) 中 sku 不在该RMA预期SKU集合
for (rma, sku), rq in sorted(RCV.items()):
    if rma in unauth_rmas or rma in TRANSIT_RMA_IDS: continue
    exp_skus = set(l[0] for l in RMA[int(rma.split('-')[-1])]['lines'])
    if sku not in exp_skus:
        diff_rows.append(dict(rma=rma, sku=sku, exp=0, recv=rq, dtype='错件',
                              diff=rq, note='实收SKU不在RMA授权清单'))
# 3) 未授权收货：整批行
for rma in unauth_rmas:
    for (r2_, sku), rq in sorted(RCV.items()):
        if r2_ == rma:
            diff_rows.append(dict(rma=rma, sku=sku, exp=0, recv=rq, dtype='未授权收货',
                                  diff=rq, note='RMA系统查无授权记录，包裹已隔离'))
# 4) 质量异常：C/D级实收行（按(rma,sku,grade)汇总，与数量差异独立）
qual_rows = []
b_rows = []
for (rma, sku, grade), q in sorted(GRADE_Q.items()):
    if grade in ('C','D'):
        qual_rows.append(dict(rma=rma, sku=sku, grade=grade, qty=q))
    elif grade == 'B':
        b_rows.append(dict(rma=rma, sku=sku, grade=grade, qty=q))

# ============ 汇总计算 ============
def cost_of(sku): return sku_cost(sku)
short_loss = sum(d['diff']*cost_of(d['sku']) for d in diff_rows if d['dtype']=='短收')
over_amt   = sum(d['diff']*cost_of(d['sku']) for d in diff_rows if d['dtype']=='多收')
wrong_amt  = sum(d['recv']*cost_of(d['sku']) for d in diff_rows if d['dtype']=='错件')
unauth_amt = sum(d['recv']*cost_of(d['sku']) for d in diff_rows if d['dtype']=='未授权收货')
# 质量成本：B级翻新费 + C/D级全额成本
REFURB_FEE = {'FW-80':0.3,'SC-250':0.5,'MP-60':0.4,'BS-300':0.5,'HT-01':2.0,'NB-DB01':0.2}  # 翻新费USD/件（规则附件给出费率表）
def refurb_fee(sku):
    # 规则：翻新费=SKU成本×15%，最低$0.20，保留2位
    c = cost_of(sku)
    return max(r2(c*0.15), 0.20)
b_qty = sum(q for (r,s,g),q in GRADE_Q.items() if g=='B')
b_cost = sum(q*refurb_fee(s) for (r,s,g),q in GRADE_Q.items() if g=='B')
c_qty = sum(q for (r,s,g),q in GRADE_Q.items() if g=='C')
d_qty = sum(q for (r,s,g),q in GRADE_Q.items() if g=='D')
qual_c_cost = sum(q*cost_of(s) for (r,s,g),q in GRADE_Q.items() if g=='C')
qual_d_cost = sum(q*cost_of(s) for (r,s,g),q in GRADE_Q.items() if g=='D')
carrier_claim = r2(qual_d_cost*0.8)   # D级承运商索赔80%
qual_total = r2(b_cost + qual_c_cost + qual_d_cost)

# RMA级统计
diff_rmas = set(d['rma'] for d in diff_rows)
qual_rmas = set(q['rma'] for q in qual_rows)
matched_rmas = set(rma for (rma,sku) in EXP if rma in recv_rmas
                   and rma not in diff_rmas and rma not in qual_rmas)
in_transit = [rma_id(s) for s in sorted(TRANSIT_SEQS)]
recv_rma_list = sorted(recv_rmas)
clean_recv = [r for r in recv_rma_list if r not in diff_rmas and r not in qual_rmas and r not in unauth_rmas]
# 有差异RMA = 数量差异∪质量异常∪未授权涉及的RMA（未授权RMA不在EXP中）
all_issue_rmas = diff_rmas | qual_rmas | set(unauth_rmas)
n_issue = len(all_issue_rmas)
# "完全匹配"RMA：有实收且无任何差异/质量异常
total_recv_rows = len(RECV)
total_recv_units = sum(r['qty'] for r in RECV)
total_exp_units = sum(EXP.values())
# 预期退货金额（MSRP口径）与实收金额
def msrp_of(s): return sku_msrp(s) or 0
exp_gmv = sum(q*msrp_of(s) for (rma,s),q in EXP.items() if rma not in TRANSIT_RMA_IDS)
recv_gmv = sum(row['qty']*msrp_of(row['sku']) for row in RECV)

# 差异RMA清单明细（每RMA一行汇总）
rma_diff_summary = []
for rma in sorted(all_issue_rmas):
    rows = [d for d in diff_rows if d['rma']==rma]
    qs = [q for q in qual_rows if q['rma']==rma]
    types = sorted(set(d['dtype'] for d in rows))
    if qs: types = types + ['质量异常']
    ch = None
    if rma in unauth_rmas:
        ch = CH_OF_UNAUTH[rma]
    else:
        ch = RMA[int(rma.split('-')[-1])]['channel']
    amt = sum(d['diff']*cost_of(d['sku']) for d in rows if d['dtype']=='短收') + \
          sum(d['diff']*cost_of(d['sku']) for d in rows if d['dtype']=='多收') + \
          sum(d['recv']*cost_of(d['sku']) for d in rows if d['dtype'] in ('错件','未授权收货'))
    # 质量相关成本并入该RMA涉及金额（B翻新费+C/D全额成本）
    for b_ in b_rows:
        if b_['rma'] == rma: amt += b_['qty']*refurb_fee(b_['sku'])
    for q_ in qual_rows:
        if q_['rma'] == rma: amt += q_['qty']*cost_of(q_['sku'])
    rma_diff_summary.append(dict(rma=rma, channel=ch, types='、'.join(types),
                                 n_diff=len(rows)+len(qs), amount=round(amt,2)))

derived = dict(
    n_rma=N_RMA, n_recv_rows=total_recv_rows, n_recv_units=total_recv_units,
    n_exp_units=total_exp_units, exp_gmv=round(exp_gmv,2), recv_gmv=round(recv_gmv,2),
    n_issue=n_issue, n_diff_rma=len(diff_rmas), n_qual_rma=len(qual_rmas),
    n_unauth=len(unauth_rmas), n_in_transit=len(in_transit),
    n_clean=len(clean_recv), n_matched=len(matched_rmas),
    short=dict(n=sum(1 for d in diff_rows if d['dtype']=='短收'),
               qty=sum(d['diff'] for d in diff_rows if d['dtype']=='短收'),
               amt=round(short_loss,2)),
    over=dict(n=sum(1 for d in diff_rows if d['dtype']=='多收'),
              qty=sum(d['diff'] for d in diff_rows if d['dtype']=='多收'),
              amt=round(over_amt,2)),
    wrong=dict(n=sum(1 for d in diff_rows if d['dtype']=='错件'),
               qty=sum(d['recv'] for d in diff_rows if d['dtype']=='错件'),
               amt=round(wrong_amt,2)),
    unauth=dict(n=len(unauth_rmas), qty=sum(d['recv'] for d in diff_rows if d['dtype']=='未授权收货'),
                amt=round(unauth_amt,2)),
    qual=dict(b_qty=b_qty, b_cost=round(b_cost,2), c_qty=c_qty, c_cost=round(qual_c_cost,2),
              d_qty=d_qty, d_cost=round(qual_d_cost,2), total=qual_total,
              carrier_claim=carrier_claim),
    diff_rows=diff_rows, qual_rows=qual_rows, rma_diff_summary=rma_diff_summary,
    in_transit=in_transit, clean_recv=clean_recv, matched_rmas=sorted(matched_rmas),
    unauth_rmas=unauth_rmas,
)
json.dump({k: v for k, v in derived.items() if k not in ('diff_rows','qual_rows','rma_diff_summary')},
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
json.dump({'diff_rows': diff_rows, 'qual_rows': qual_rows, 'b_rows': b_rows,
           'rma_diff_summary': rma_diff_summary},
          open(os.path.join(TMP, 'derived_detail.json'), 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 RMA退货预期清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'RMA预期清单'
hdr = ['RMA编号','原订单号','渠道/站点','目标处理仓','SKU编码','商品名称','预期数量','预期退货金额USD','退货原因','RMA创建日期','RMA状态']
data = []
for r in RMA_PLAN:
    for (sku, qty) in r['lines']:
        data.append([rma_id(r['seq']), order_no(r['seq']), r['channel'], r['wh'],
                     sku, SKU_NAME[sku], qty, round(qty*msrp_of(sku),2), r['reason'],
                     r['create'], r['status']])
style_sheet(ws, hdr, data, [14,14,16,10,10,16,8,14,14,12,12],
 '棉朵BloomBaby · 附件01 RMA退货预期清单（2025-10-27~10-31收货周口径，46个RMA/83行）',
 notes=['口径说明：①预期退货金额USD=预期数量×SKU建议零售价（退款核对口径）；②RMA状态=运输中表示截至2025-11-01尚未到仓；③同一RMA多SKU行分别授权，匹配键=RMA编号+SKU编码；④本表为仓库收货核对的"应收"基准。'])
wb.save(os.path.join(ATT, '附件01_RMA退货预期清单.xlsx'))

# ============ 附件02 退货实收扫码清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '实收扫码清单'
hdr = ['收货批次号','收货日期','扫码员','RMA编号','渠道/站点','实收SKU','商品名称','实收数量','质检等级','备注']
RMA_CHANNEL = {rma_id(r['seq']): r['channel'] for r in RMA_PLAN}
RMA_CHANNEL.update(CH_OF_UNAUTH)
data = []
for row in sorted(RECV, key=lambda x: (x['batch'], x['rma'], x['sku'])):
    ch = RMA_CHANNEL.get(row['rma'], '—')
    data.append([row['batch'], row['bdate'], row['operator'], row['rma'], ch,
                 row['sku'], SKU_NAME.get(row['sku'],'—'), row['qty'], row['grade'], row['note'] or '—'])
style_sheet(ws, hdr, data, [13,11,8,15,16,10,16,8,9,26],
 f'棉朵BloomBaby · 附件02 退货实收扫码清单（2025-10-27~10-31，共{len(RECV)}行/{total_recv_units}件）',
 notes=['口径说明：①质检等级：A=可再售直接上架、B=需翻新后上架、C=报废、D=运输损坏；②同一RMA同一SKU可能多条记录（多包裹拆分收货），判定时须先按（RMA编号+SKU编码）汇总数量再与预期比对（RR-03）；③备注含"扫码SKU与RMA授权不符""RMA系统查无授权记录"的行为待核实行。'])
wb.save(os.path.join(ATT, '附件02_退货实收扫码清单.xlsx'))

# ============ 附件03 逆向履约规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '逆向履约规则'
hdr = ['规则编号','规则名称','口径','说明']
rules = [
 ['RR-01','差异匹配口径','预期基准=附件01按（RMA编号+SKU编码）汇总的预期数量；实收基准=附件02按（RMA编号+SKU编码）汇总的实收数量（多包裹拆分行先汇总）；同一RMA同一SKU的多条实收记录合并为一个比对单元','不允许按单条实收记录直接比对'],
 ['RR-02','差异分类','四类数量差异+一类质量异常：①短收=实收数量<预期数量；②多收=实收数量>预期数量；③错件=实收SKU未出现在该RMA预期SKU清单（该SKU全部实收量计错件，不参与该RMA其他SKU的短收/多收配对）；④未授权收货=实收RMA编号在附件01中不存在（整批实收行计入）；⑤质量异常=质检等级C或D的实收数量（与数量差异独立统计）','错件与短收可并存：预期SKU被错件替换时，预期SKU按短收计、错收SKU按错件计'],
 ['RR-03','数量容差','无容差：任何数量差（≥1件）即为差异；B级翻新件不视为差异（属正常质检分级）','A/B级质检不改变数量口径'],
 ['RR-04','差异金额口径（USD）','短收损失=Σ短收件数×SKU采购成本；多收占用=Σ多收件数×SKU采购成本（性质=待退回/待核实，非损失）；错件待处理=Σ错件实收件数×错收SKU采购成本；未授权金额=Σ未授权实收件数×SKU采购成本；质量成本=B级件数×翻新费+C级件数×SKU成本+D级件数×SKU成本','采购成本见附件04；翻新费=SKU成本×15%（最低$0.20/件）'],
 ['RR-05','承运商索赔','质检等级D（运输损坏）的件数×SKU成本×80%计入预计承运商索赔额（抵减项，不计入损失）；索赔由逆向物流专员在收货后5个工作日内发起','仅D级可索赔，C级为商品自身质量问题不可索赔'],
 ['RR-06','处理时限','全部差异须在收货后48小时内完成核实标记；未授权收货包裹一律隔离，48小时内联系渠道客服核实；核实为渠道漏开RMA的补录后按正常退货处理，无法核实的按拒收退回','逾期未核实差异升级至运营经理'],
 ['RR-07','重上架判定','质检A级直接回架销售；B级翻新后回架；C级报废（成本全额损失）；D级报废并索赔；差异未核实前相关SKU批次冻结上架','与RR-04质量成本口径联动'],
 ['RR-08','报告口径','差异率=有差异RMA数（数量差异∪质量异常∪未授权涉及的RMA去重）÷有实收RMA数（不含运输中在途）；金额一律USD；百分比须标注分子分母','在途RMA单列不计入分母'],
]
style_sheet(ws, hdr, rules, [10,16,95,45],
 '棉朵BloomBaby · 附件03 逆向履约规则与差异判定标准 RR-01~08',
 notes=['说明：①本规则为2025-10-15版，黑五期间沿用；②错件判定的关键是"实收SKU∉该RMA预期SKU集合"，而非SKU本身是否在售；③质量异常与数量差异相互独立，同一RMA可同时命中多类。'])
wb.save(os.path.join(ATT, '附件03_逆向履约规则与差异判定标准.xlsx'))

# ============ 附件04 SKU成本与退货价值参数 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU成本参数'
hdr = ['SKU编码','商品名称','一级类目','采购成本USD','建议零售价USD','退货处理费USD/件','翻新成本费率','可再售回收率']
data = []
for s in M.SKUS:
    if s[0] not in SKU_POOL: continue
    data.append([s[0], s[1], s[2], s[6], s[7], 0.5 if s[6]>=30 else 0.3,
                 '成本×15%（最低$0.20）', 'A级95%/B级70%'])
style_sheet(ws, hdr, data, [10,16,10,12,14,14,20,16],
 '棉朵BloomBaby · 附件04 SKU成本与退货价值参数（2025-10-31）',
 notes=['口径说明：①采购成本USD用于RR-04差异金额测算；②退货处理费=收货拆包+质检人工费（本报告不计入差异金额，仅供成本核算参考）；③翻新成本费率适用于B级件（RR-04）；④可再售回收率供售后回收价值评估参考。'])
wb.save(os.path.join(ATT, '附件04_SKU成本与退货价值参数.xlsx'))

# ============ 附件05 退货物流在途与批次 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '退货在途批次'
hdr = ['收货批次号','承运商','渠道范围','包裹数','总件数','批次状态','预计/实际到仓日','备注']
data = [
 ['RET-1027-A','FedEx Ground','Amazon US+DE','18','46','已收货','2025-10-27','本周首批'],
 ['RET-1028-B','UPS','Amazon US+UK+Shopify','15','39','已收货','2025-10-28','含1批破损件'],
 ['RET-1029-B','DHL eCommerce','Amazon DE+UK','12','31','已收货','2025-10-29','欧区集中到仓'],
 ['RET-1030-C','USPS','Shopify+TikTok','14','35','已收货','2025-10-30','独立站退货激增'],
 ['RET-1031-C','Estafeta','Mercado Libre','9','22','已收货','2025-10-31','墨西哥站周结'],
 ['RET-1101-D','FedEx Ground','Amazon US','—','—','在途','预计2025-11-03','黑五后首批'],
 ['RET-1102-D','UPS','Amazon EU','—','—','在途','预计2025-11-04','含RMA运输中单'],
]
style_sheet(ws, hdr, data, [13,16,20,8,8,10,14,24],
 '棉朵BloomBaby · 附件05 退货物流在途与批次信息（截至2025-11-01）',
 notes=['口径说明：①在途批次（RET-1101-D/1102-D）对应RMA状态=运输中的8个RMA，未到仓不参与本次差异核验；②包裹数为承运商面单数，与RMA数不必一一对应；③墨西哥站走Estafeta陆运，时效较长。'])
wb.save(os.path.join(ATT, '附件05_退货物流在途与批次信息.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
# Sheet1 差异汇总
ws = wb.active; ws.title = '差异汇总'
hdr = ['指标','数值','口径说明']
issue_rate = n_issue / len(recv_rma_list) * 100
data = [
 ['RMA总数（预期清单）', N_RMA, '附件01全部RMA'],
 ['有实收RMA数（分母）', len(recv_rma_list), '截至2025-11-01已到仓且有扫码记录的RMA，不含运输中在途8个'],
 ['运输中在途RMA数', len(in_transit), 'RMA状态=运输中，未到仓不参与差异判定'],
 ['差异RMA数（分子）', n_issue, '数量差异∪质量异常∪未授权涉及的RMA去重'],
 ['差异率', f'{issue_rate:.1f}%', f'{n_issue}/{len(recv_rma_list)}'],
 ['差异行数（短收/多收/错件/未授权）', len(diff_rows), '按（RMA+SKU）比对单元计'],
 ['其中：短收', derived['short']['n'], f"{derived['short']['qty']}件/${derived['short']['amt']:,.2f}"],
 ['其中：多收', derived['over']['n'], f"{derived['over']['qty']}件/$占用{derived['over']['amt']:,.2f}"],
 ['其中：错件', derived['wrong']['n'], f"{derived['wrong']['qty']}件/${derived['wrong']['amt']:,.2f}"],
 ['其中：未授权收货', derived['unauth']['n'], f"{derived['unauth']['qty']}件/${derived['unauth']['amt']:,.2f}"],
 ['质量异常（C/D级件数）', c_qty+d_qty, f"C级{c_qty}件/D级{d_qty}件；另有B级翻新{b_qty}件"],
 ['质量相关成本合计USD', qual_total, f"B翻新${b_cost:,.2f}+C损失${qual_c_cost:,.2f}+D损失${qual_d_cost:,.2f}"],
 ['预计承运商索赔USD（抵减项）', carrier_claim, 'D级件数×成本×80%'],
 ['实收总量', f'{total_recv_units}件/{total_recv_rows}行', '含未授权收货'],
]
style_sheet(ws, hdr, data, [34,16,80],
 '棉朵BloomBaby · 退货收货差异核验报告（收货周2025-10-27~10-31，基准日2025-11-01）',
 notes=['口径：差异判定按RR-01~03；金额按RR-04/05；差异率分母=有实收RMA数（不含在途）。'])
# Sheet2 RMA级差异明细
ws2 = wb.create_sheet('RMA级差异明细')
hdr2 = ['RMA编号','渠道/站点','差异类型','差异比对单元数','涉及金额USD','处理建议']
SUG = {'短收':'核实少发原因：渠道漏发→补发或退款；仓库漏扫→补扫重判',
       '多收':'多收件隔离核实：客户多寄→联系退回；仓库错扫→修正',
       '错件':'错收SKU隔离：确认责任方（客户错寄/仓库错发），预期SKU按短收流程处理',
       '未授权收货':'包裹隔离，48h内联系渠道客服核实，无法核实按拒收退回',
       '质量异常':'C/D级报废处理，D级5个工作日内发起承运商索赔；B级翻新回架'}
data2 = []
for s_ in rma_diff_summary:
    main_type = s_['types'].split('、')[0]
    data2.append([s_['rma'], s_['channel'], s_['types'], s_['n_diff'], s_['amount'], SUG.get(main_type,'按规则处理')])
style_sheet(ws2, hdr2, data2, [15,16,22,14,14,52], f'RMA级差异明细（{len(data2)}个差异RMA）',
 notes=['每行=一个有差异的RMA；差异类型可为多类组合（如"短收、错件"）；涉及金额=该RMA差异行金额+质量相关成本合计（USD，口径见RR-04/05）。'])
# Sheet3 差异行级明细
ws3 = wb.create_sheet('差异行级明细')
hdr3 = ['RMA编号','SKU编码','商品名称','预期数量','实收数量','差异类型','差异件数','差异金额USD','判定说明']
data3 = []
for d in sorted(diff_rows, key=lambda x:(x['rma'],x['sku'])):
    amt = (d['diff'] if d['dtype']=='短收' else d['diff'] if d['dtype']=='多收' else d['recv'])*cost_of(d['sku'])
    data3.append([d['rma'], d['sku'], SKU_NAME.get(d['sku'],'—'), d['exp'], d['recv'],
                  d['dtype'], d['diff'] if d['dtype'] in ('短收','多收') else d['recv'],
                  round(amt,2), d['note']])
style_sheet(ws3, hdr3, data3, [15,10,16,9,9,12,9,13,30], '差异行级明细（按RMA+SKU比对单元）',
 notes=['错件行的"预期数量"=0、"差异件数"=实收数量；未授权行RMA编号在附件01中不存在。'])
# Sheet4 质量异常明细
ws4 = wb.create_sheet('质量异常明细')
hdr4 = ['RMA编号','SKU编码','商品名称','质检等级','件数','处理流向','成本影响USD']
data4 = []
for q in sorted(qual_rows + b_rows, key=lambda x:(x['rma'],x['sku'],x['grade'])):
    flow = {'B':'翻新后回架','C':'报废','D':'报废+承运商索赔'}[q['grade']]
    cost = refurb_fee(q['sku'])*q['qty'] if q['grade']=='B' else cost_of(q['sku'])*q['qty']
    data4.append([q['rma'], q['sku'], SKU_NAME.get(q['sku'],'—'), q['grade'], q['qty'], flow, round(cost,2)])
style_sheet(ws4, hdr4, data4, [15,10,16,9,8,16,14], '质量异常明细（C/D级）与B级翻新统计',
 notes=['B级件不计入差异但计入翻新成本；C级=商品自身质量报废；D级=运输损坏可索赔80%。'])
# Sheet5 口径说明
ws5 = wb.create_sheet('口径说明')
hdr5 = ['项目','口径']
data5 = [
 ['数据基准','收货周2025-10-27~10-31实收扫码 vs RMA预期清单；基准日2025-11-01'],
 ['匹配键','RMA编号+SKU编码；多包裹拆分行先汇总（RR-01/03）'],
 ['差异分类','短收/多收/错件/未授权收货/质量异常五类（RR-02）'],
 ['金额口径','差异金额按SKU采购成本USD；预期退货金额按建议零售价USD（两套口径勿混用）'],
 ['差异率','有差异RMA数÷有实收RMA数（不含运输中在途8个）'],
 ['在途RMA','RMA状态=运输中的8个（seq 1039~1046）未到仓，不参与本次核验，见附件05'],
 ['边界案例','①错件RMA预期SKU按短收+错收SKU按错件双计；②未授权收货3批已隔离待核实；③B级翻新正常流程不算差异；④D级损失可索赔80%（抵减项）'],
]
style_sheet(ws5, hdr5, data5, [16,100], '口径说明')
wb.save(os.path.join(DEL, '退货收货差异核验报告.xlsx'))

# 打印关键数字供核对
print('RMA:', N_RMA, 'recv_rows:', total_recv_rows, 'recv_units:', total_recv_units,
      'exp_units:', total_exp_units)
print('issue_rmas:', n_issue, 'diff_rma:', len(diff_rmas), 'qual_rma:', len(qual_rmas),
      'unauth:', len(unauth_rmas), 'in_transit:', len(in_transit), 'clean:', len(clean_recv))
print('diff_rows:', len(diff_rows))
for k in ('short','over','wrong','unauth'):
    print(k, derived[k])
print('qual:', derived['qual'])
print('exp_gmv:', exp_gmv, 'recv_gmv:', recv_gmv)
print('issue_rate:', f'{issue_rate:.1f}%')
print('rma_diff_summary:', len(rma_diff_summary))
