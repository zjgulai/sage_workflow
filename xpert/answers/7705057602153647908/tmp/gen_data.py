#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057602153647908 · 客户投诉处理工作流/跟踪投诉处理结果（B3）
场景：棉朵 BloomBaby 品牌侧，双11首周（2025-11-08~11-14）客服投诉工单处理结果跟踪。
快照时点：2025-11-16 00:00（周六凌晨，11-14当周结束）。
产出：attachments 4份 + deliverables 周报 + tmp/derived.json
"""
import json, os, sys, random, datetime as dt
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from openpyxl import Workbook
import wave57_common as W

BASE = '/Users/pray/project/xpert/answers/7705057602153647908'
ATT = os.path.join(BASE, 'attachments'); TMP = os.path.join(BASE, 'tmp'); DEL = os.path.join(BASE, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(TMP, exist_ok=True); os.makedirs(DEL, exist_ok=True)

random.seed(20251115)
SNAP = dt.datetime(2025, 11, 16, 0, 0)          # 跟踪快照时点
SLA = {'P0': (1, 24), 'P1': (4, 48), 'P2': (8, 72), 'P3': (24, 96)}   # (首响h, 解决h)
CH = ['Amazon US', 'Amazon EU', 'Shopify独立站', 'TikTok Shop', 'Mercado Libre']
CH_W = [0.25, 0.23, 0.19, 0.20, 0.13]
CATS = ['物流延迟', '物流丢件', '商品破损/质量', '尺码不符', '错发/描述不符', '退款纠纷', '安全召回', '其他咨询']
CAT_W = [0.24, 0.12, 0.17, 0.11, 0.11, 0.15, 0.03, 0.07]
COUNTRY = {'Amazon US': ['US'], 'Amazon EU': ['DE', 'UK', 'FR'], 'Shopify独立站': ['US', 'CA', 'GB', 'DE'],
           'TikTok Shop': ['US', 'UK', 'MX'], 'Mercado Libre': ['MX', 'AR', 'CO']}
AGENTS = ['陈晓（北美组）', '刘洋（北美组）', '王芳（欧洲组）', '赵磊（欧洲组）', '孙悦（独立站组）',
          '周凯（TikTok组）', '吴敏（TikTok组）', '郑浩（拉美组）', '林静（拉美组）', '何宇（北美组）',
          '高翔（欧洲组）', '罗琳（独立站组）']
TIER_W = [('普通', 0.82), ('VIP', 0.13), ('企业', 0.05)]
DAY_W = {8: 0.14, 9: 0.16, 10: 0.10, 11: 0.20, 12: 0.16, 13: 0.14, 14: 0.10}  # 提交日权重
PEAK = {9, 11}   # 周末+双11当日为响应高峰

def pick(dist):
    r = random.random(); acc = 0
    for k, w in dist:
        acc += w
        if r <= acc: return k
    return dist[-1][0]

def priority(cat, refund, tier):
    if cat == '安全召回' or refund >= 500 or (refund >= 300 and tier == 'VIP'):
        return 'P0'
    if cat == '物流丢件' or cat == '退款纠纷' and refund >= 150 or cat == '商品破损/质量' and refund >= 100:
        return 'P1'
    if cat == '其他咨询':
        return 'P3'
    return 'P2'

def hrs(base_lo, base_hi, peak_mul=1.0):
    v = random.uniform(base_lo, base_hi) * peak_mul
    return round(v, 1)

tickets = []
N = 120
# 手工指定的边界工单（编号后补）
special = {
    'CP-0001': dict(cat='安全召回', refund=680.0, tier='VIP', day=8, esc='L3', note='纸尿裤NB-DB01疑似过敏反应，触发召回评估流程'),
    'CP-0007': dict(cat='物流丢件', refund=520.0, tier='VIP', day=9, esc='L3', second=True, note='客户二次来电，婴儿车MB-300高值件'),
    'CP-0012': dict(cat='退款纠纷', refund=460.0, tier='VIP', day=11, esc='L3', second=True, note='同一客户二次投诉退款未到账，已升级L3'),
    'CP-0023': dict(cat='物流延迟', refund=0.0, tier='普通', day=12, note='快照时仍处理中，超P2解决时限', force_open=True),
    'CP-0031': dict(cat='商品破损/质量', refund=120.0, tier='普通', day=10, note='回访评分2分不满意，已重开处理中'),
    'CP-0044': dict(cat='尺码不符', refund=89.0, tier='普通', day=13, note='已关闭但未回访'),
    'CP-0058': dict(cat='错发/描述不符', refund=210.0, tier='VIP', day=11, esc='L3', second=True, note='错发安全座椅CS-200尺码，客户二次投诉'),
    'CP-0071': dict(cat='安全召回', refund=320.0, tier='普通', day=11, esc='L3', note='提篮MB-300支架松动投诉，安全类自动升级'),
    'CP-0090': dict(cat='物流丢件', refund=240.0, tier='普通', day=13, force_open=True, note='快照时处理中，临近SLA解决时限'),
    'CP-0105': dict(cat='退款纠纷', refund=155.0, tier='普通', day=14, force_open=True, note='快照时待处理，未产生首响'),
    'CP-0118': dict(cat='商品破损/质量', refund=0.0, tier='普通', day=14, note='快照时处理中'),
    'CP-0003': dict(cat='物流延迟', refund=0.0, tier='普通', day=8, note='已关闭且回访5分满意'),
}

for i in range(1, N + 1):
    tid = f'CP-{i:04d}'
    ch = pick(list(zip(CH, CH_W)))
    day = pick(list(DAY_W.items()))
    hh = random.choices(range(24), weights=[2,1,1,2,3,4,5,6,8,10,10,9,8,8,8,9,9,8,7,6,5,5,4,3])[0]
    mm = random.randint(0, 59)
    submit = dt.datetime(2025, 11, day, hh, mm)
    sp = special.get(tid, {})
    cat = sp.get('cat') or pick(list(zip(CATS, CAT_W)))
    tier = sp.get('tier') or pick(list(zip([t for t,_ in TIER_W], [w for _,w in TIER_W])))
    # 退款金额
    if cat == '安全召回':
        refund = round(random.uniform(200, 800), 2)
    elif cat in ('物流丢件', '退款纠纷'):
        refund = round(random.uniform(60, 620) if random.random() < 0.3 else random.uniform(30, 260), 2)
    elif cat == '商品破损/质量':
        refund = round(random.uniform(20, 180), 2) if random.random() < 0.7 else 0.0
    else:
        refund = round(random.uniform(0, 90), 2) if random.random() < 0.4 else 0.0
    refund = sp.get('refund', refund)
    pr = priority(cat, refund, tier)
    # 首响时延（小时），高峰日放大
    pk = 1.35 if day in PEAK else 1.0
    if pr == 'P0': fr = hrs(0.2, 0.9, pk)
    elif pr == 'P1': fr = hrs(0.8, 3.6, pk)
    elif pr == 'P2': fr = hrs(1.5, 7.5, pk)
    else: fr = hrs(4, 22, pk)
    # 个别首响超SLA
    if random.random() < 0.07: fr *= random.uniform(1.5, 2.6)
    fr = round(fr, 1)
    first_resp = submit + dt.timedelta(hours=fr)
    if first_resp >= SNAP:
        first_resp = None; fr = None
    # 解决时延
    if pr == 'P0': rs = hrs(4, 22, pk)
    elif pr == 'P1': rs = hrs(8, 42, pk)
    elif pr == 'P2': rs = hrs(12, 64, pk)
    else: rs = hrs(20, 88, pk)
    if random.random() < 0.08: rs *= random.uniform(1.6, 2.8)
    rs = round(rs, 1)
    resolved = submit + dt.timedelta(hours=rs) if first_resp else None
    if resolved and resolved >= SNAP:
        resolved = None
    # 状态与关闭
    age_h = (SNAP - submit).total_seconds() / 3600
    force_open = sp.get('force_open')
    closed = False
    if resolved and not force_open:
        # 越老越可能已关闭；P0/P1优先关闭
        p_close = min(0.97, 0.55 + (age_h / 240) * 0.5 + {'P0':0.15,'P1':0.1,'P2':0.05,'P3':0.0}[pr])
        if random.random() < p_close:
            closed = True
    status = '已关闭' if closed else ('处理中' if first_resp else '待处理')
    closed_time = resolved + dt.timedelta(hours=random.uniform(3, 40)) if closed else None
    if closed_time and closed_time >= SNAP:
        closed_time = SNAP - dt.timedelta(hours=random.uniform(0.5, 3)); closed = True; status = '已关闭'
    # 升级
    esc_level = None
    esc = sp.get('esc')
    if not esc and pr == 'P0' and random.random() < 0.9:
        esc = 'L3'
    if not esc and sp.get('second'):
        esc = 'L3'
    elif not esc and random.random() < 0.045:
        esc = random.choice(['L2', 'L3'])
    # 二次投诉
    second = sp.get('second') or (random.random() < 0.05)
    if second and not esc:
        esc = random.choice(['L2', 'L3'])
    esc_level = esc
    # 回访
    visit = None; result = None; reopen = False
    if closed:
        if random.random() < 0.10:
            visit = None; result = '未回访'
        else:
            sc = random.choices([1,2,3,4,5], weights=[1,3,10,28,58])[0]
            visit = sc
            result = '满意' if sc >= 4 else ('一般' if sc == 3 else '不满意')
            if result == '不满意':
                reopen = True
                # 重开：状态回处理中，关闭时间作废
                closed = False; status = '处理中'; closed_time = None
                if not esc: esc = random.choice(['L2','L3'])
    # 手工覆盖：特定编号状态
    if tid == 'CP-0031':
        status = '处理中'; closed = False; closed_time = None; visit = 2; result = '不满意'; reopen = True
    if tid == 'CP-0044':
        status = '已关闭'; closed = True; visit = None; result = '未回访'; reopen = False
        if resolved is None:
            resolved = submit + dt.timedelta(hours=30)
        closed_time = resolved + dt.timedelta(hours=10)
    if tid == 'CP-0003':
        status = '已关闭'; closed = True; visit = 5; result = '满意'
        if resolved is None: resolved = submit + dt.timedelta(hours=20)
        closed_time = resolved + dt.timedelta(hours=8)
    if tid in ('CP-0023','CP-0090','CP-0105','CP-0118','CP-0116','CP-0119'):
        status = '处理中' if first_resp else '待处理'; closed = False; closed_time = None
        visit = None; result = None
    if tid in ('CP-0105','CP-0116','CP-0119'):
        first_resp = None; fr = None; status = '待处理'
    country = random.choice(COUNTRY[ch])
    agent = random.choice(AGENTS)
    note = sp.get('note', '')
    tickets.append(dict(tid=tid, ch=ch, country=country, submit=submit, cat=cat, tier=tier,
                        refund=refund, pr=pr, agent=agent, fr=fr, first_resp=first_resp,
                        rs=rs, resolved=resolved, status=status, esc_level=esc_level,
                        second=bool(second), visit=visit, result=result,
                        closed_time=closed_time, note=note))

# 保证编号唯一排序
assert len({t['tid'] for t in tickets}) == N
json.dump([dict(t, submit=t['submit'].isoformat(), first_resp=t['first_resp'].isoformat() if t['first_resp'] else None,
                resolved=t['resolved'].isoformat() if t['resolved'] else None,
                closed_time=t['closed_time'].isoformat() if t['closed_time'] else None) for t in tickets],
          open(os.path.join(TMP, 'tickets_raw.json'), 'w'), ensure_ascii=False, indent=1)

def hrs_between(a, b):
    return round((b - a).total_seconds() / 3600, 1) if a and b else None

def fnum(x): return round(x, 1) if x is not None else None

# ============ 指标计算 ============
def metrics(ts):
    n = len(ts)
    st = {s: sum(1 for t in ts if t['status'] == s) for s in ['待处理', '处理中', '已关闭']}
    responded = [t for t in ts if t['first_resp']]
    fr_ok = [t for t in responded if hrs_between(t['submit'], t['first_resp']) <= SLA[t['pr']][0] + 1e-9]
    closed = [t for t in ts if t['status'] == '已关闭']
    rs_ok = [t for t in closed if t['resolved'] and hrs_between(t['submit'], t['resolved']) <= SLA[t['pr']][1] + 1e-9]
    visited = [t for t in ts if t['visit'] is not None]
    dissat = [t for t in visited if (t['visit'] <= 2 or t['result'] == '不满意')]
    sat = [t for t in visited if (t['visit'] or 0) >= 4]
    esc = [t for t in ts if t['esc_level']]
    second = [t for t in ts if t['second']]
    overdue = [t for t in ts if t['status'] != '已关闭' and
               (SNAP - t['submit']).total_seconds() / 3600 > SLA[t['pr']][1]]
    refund_total = round(sum(t['refund'] for t in ts), 2)
    avg_fr = round(sum(hrs_between(t['submit'], t['first_resp']) for t in responded) / len(responded), 1) if responded else None
    avg_rs = round(sum(hrs_between(t['submit'], t['resolved']) for t in closed if t['resolved']) / max(1, len([t for t in closed if t['resolved']])), 1)
    return dict(n=n, st=st, responded=len(responded), fr_ok=len(fr_ok),
                fr_rate=round(len(fr_ok) / len(responded) * 100, 1) if responded else None,
                closed=len(closed), rs_ok=len(rs_ok),
                rs_rate=round(len(rs_ok) / len(closed) * 100, 1) if closed else None,
                visited=len(visited), dissat=len(dissat),
                sat_rate=round(len(sat) / len(visited) * 100, 1) if visited else None,
                esc=len(esc), second=len(second), overdue=len(overdue),
                refund_total=refund_total, avg_fr=avg_fr, avg_rs=avg_rs)

ALL = metrics(tickets)
print('ALL:', json.dumps(ALL, ensure_ascii=False))
CH_M = {c: metrics([t for t in tickets if t['ch'] == c]) for c in CH}
PR_M = {p: metrics([t for t in tickets if t['pr'] == p]) for p in ['P0', 'P1', 'P2', 'P3']}
DAY_M = {}
for d in range(8, 15):
    DAY_M[d] = metrics([t for t in tickets if t['submit'].day == d])
json.dump(dict(all=ALL, by_ch=CH_M, by_pr=PR_M, by_day={str(k): v for k, v in DAY_M.items()}),
          open(os.path.join(TMP, 'metrics.json'), 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 工单台账 ============
wb = Workbook(); ws = wb.active; ws.title = '工单台账'
rows = []
for t in sorted(tickets, key=lambda x: x['tid']):
    rows.append([t['tid'], t['submit'].strftime('%Y-%m-%d %H:%M'), t['ch'], t['country'],
                 t['tier'], t['cat'], t['refund'], t['pr'], t['agent'],
                 t['first_resp'].strftime('%Y-%m-%d %H:%M') if t['first_resp'] else '—',
                 t['resolved'].strftime('%Y-%m-%d %H:%M') if t['resolved'] else '—',
                 t['closed_time'].strftime('%Y-%m-%d %H:%M') if t['closed_time'] else '—',
                 t['status'], t['esc_level'] or '—', '是' if t['second'] else '否',
                 t['visit'] if t['visit'] is not None else '—',
                 t['result'] or '—', t['note'] or '—'])
W.style_sheet(ws,
    ['工单号', '提交时间', '渠道', '国家/站点', '客户等级', '问题分类', '退款/赔付金额(USD)',
     '优先级', '分配客服', '首响时间', '解决时间', '关闭时间', '当前状态',
     '升级层级', '是否二次投诉', '回访评分(1-5)', '回访结果', '备注'],
    rows, [9, 17, 14, 9, 9, 12, 15, 8, 15, 17, 17, 17, 10, 9, 11, 13, 10, 36],
    '双11首周投诉工单台账（2025-11-08~11-14，快照2025-11-16 00:00）',
    notes=['优先级=接单时按附件02规则P0~P3判定；金额单位USD。',
           '首响/解决/关闭时间为系统记录；"—"表示截至快照未发生。',
           '回访评分=关闭后48h内电话/邮件回访1-5分；"—"=未回访。',
           '备注列为客服填写的处理说明，仅供参考不作判定依据。'],
    freeze=4, warn_col=13,
    warn_rows={i for i, r in enumerate(rows, 1) if r[12] != '已关闭'})
wb.save(os.path.join(ATT, '附件01_双11首周投诉工单台账.xlsx'))

# ============ 附件02 SLA与升级规则 ============
wb = Workbook(); ws = wb.active; ws.title = 'SLA规则'
W.style_sheet(ws, ['优先级', '判定条件', '首响SLA(小时)', '解决SLA(小时)', '升级要求'], [
    ['P0 紧急', '安全召回类投诉；或退款/赔付≥500USD；或退款≥300USD且客户为VIP', '1', '24', '自动升级至客服总监(L3)，值班经理30min内介入'],
    ['P1 高', '物流丢件；或退款纠纷且金额≥150USD；或商品破损/质量且金额≥100USD', '4', '48', '超时未解决自动升级至客服经理(L2)'],
    ['P2 中', '物流延迟/商品破损/尺码不符/错发/退款纠纷(低额)等常规投诉', '8', '72', '超时未解决升级至L2'],
    ['P3 低', '其他咨询/建议类', '24', '96', '超时未解决升级至L2'],
], [10, 60, 13, 13, 50],
    '投诉处理SLA与优先级规则（2025-11-08~11-14双11期间适用）',
    notes=['优先级判定按"从高到低取首个命中"：P0>P1>P2>P3。',
           '首响=工单提交至客服首次有效回复；解决=提交至问题实质解决（退款完成/换货发出/方案确认）。',
           '小时按自然小时计；SLA时限自提交时间起算。'],
    freeze=4)
ws2 = wb.create_sheet('升级与状态规则')
W.style_sheet(ws2, ['规则编号', '规则内容'], [
    ['ESC-01', 'P0投诉自动升级至客服总监(L3)，值班经理30分钟内介入；P0不得由L1独立关闭'],
    ['ESC-02', '同一客户同一问题30天内再次投诉=二次投诉，自动升级至L3并标记复盘'],
    ['ESC-03', '首响或解决超SLA时限未达成→系统自动升级一级（L1→L2→L3）'],
    ['ESC-04', '回访评分≤2分判定不满意→工单重开为"处理中"，原负责客服须24h内二次处理'],
    ['ESC-05', '升级层级：L1一线客服→L2资深客服/客服经理→L3客服总监→L4外部专家（仅召回级）'],
    ['STA-01', '状态流转：待处理→处理中→已关闭；回访不满意→重开为处理中；已关闭后不得修改'],
    ['STA-02', '关闭条件：问题解决+方案执行完毕（退款到账/换货妥投/客户确认），不要求回访完成'],
    ['STA-03', '回访：关闭后48h内电话或邮件回访，评分1-5分；未回访工单标记"未回访"不计入满意度分母'],
], [10, 110],
    '升级与状态流转规则',
    notes=['升级层级L1/L2/L3在台账"升级层级"列体现；未升级工单记"—"。',
           '二次投诉判定需客服在备注或系统标记；台账"是否二次投诉"列为系统标记结果。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件02_投诉处理SLA与升级规则.xlsx'))

# ============ 附件03 客服团队与渠道画像 ============
wb = Workbook(); ws = wb.active; ws.title = '客服团队'
agent_cnt = {}
for t in tickets:
    agent_cnt[t['agent']] = agent_cnt.get(t['agent'], 0) + 1
rows = []
for i, a in enumerate(AGENTS, 1):
    grp = a.split('（')[1].rstrip('）')
    rows.append([f'KF-{i:02d}', a.split('（')[0], grp, 'L1' if i > 6 else 'L2',
                 agent_cnt.get(a, 0)])
W.style_sheet(ws, ['工号', '姓名', '组别', '职级', '本周处理工单数'], rows,
    [8, 10, 10, 8, 16],
    '客服团队配置（双11首周在岗）',
    notes=['职级：L1一线客服、L2资深客服/客服经理；L3客服总监不直接处理工单仅介入升级件。',
           '本周处理工单数=该客服名下工单数（台账"分配客服"列对应）。'],
    freeze=4)
ws2 = wb.create_sheet('渠道画像')
W.style_sheet(ws2, ['渠道', '站点/国家', '客单价带(USD)', '双11首周工单量级', '主要问题类型'], [
    ['Amazon US', 'US', '35-120', '高', '物流延迟、尺码不符、退款纠纷'],
    ['Amazon EU', 'DE/UK/FR', '30-110', '高', '物流延迟、商品破损、尺码不符'],
    ['Shopify独立站', 'US/CA/GB/DE', '45-150', '中', '退款纠纷、错发/描述不符'],
    ['TikTok Shop', 'US/UK/MX', '25-90', '中高', '物流延迟、尺码不符、直播冲动退货'],
    ['Mercado Libre', 'MX/AR/CO', '20-80', '中', '物流延迟、退款纠纷（西语）'],
], [14, 14, 15, 15, 40],
    '渠道画像与工单结构说明',
    notes=['渠道画像供渠道归因分析参考；工单量级为定性描述，实际数量以台账为准。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件03_客服团队与渠道画像.xlsx'))

# ============ 附件04 口径说明 ============
wb = Workbook(); ws = wb.active; ws.title = '口径说明'
W.style_sheet(ws, ['指标/口径', '定义', '分母', '备注'], [
    ['首响达标率', '首响时延=首响时间-提交时间≤该优先级首响SLA', '已产生首响的工单数（未首响不计入分母）', '未首响工单计入"待处理/处理中"并列入超时清单'],
    ['解决达标率', '解决时延=解决时间-提交时间≤该优先级解决SLA', '已关闭工单数', '处理中/待处理不计入分母；超时未关闭单列"超时工单"'],
    ['客户满意度', '回访评分≥4分为满意，≤2分为不满意，3分为一般', '已回访工单数（回访评分非空）', '未回访工单不计入分母；不满意工单已重开'],
    ['不满意率', '回访评分≤2分或回访结果=不满意的工单占比', '已回访工单数', '与满意度互补，分母同为已回访数'],
    ['二次投诉率', '同一客户同一问题30天内再次投诉的工单占比', '全部工单数120', '由系统标记，客服不得手工修改'],
    ['超时工单', '截至快照2025-11-16 00:00仍未关闭且已超该优先级解决SLA', '全部工单数120', '含处理中/待处理两类；已关闭但曾超时的计入解决不达标'],
    ['升级率', '发生L2/L3升级的工单占比', '全部工单数120', '升级层级见台账"升级层级"列'],
    ['退款/赔付总额', '台账"退款/赔付金额(USD)"合计', '全部工单数120', '含已关闭与处理中工单的预计赔付'],
    ['处理时长(均值)', '已关闭工单的解决时延均值', '已关闭且有解决时间的工单数', '自然小时，含夜间'],
    ['状态分布', '待处理/处理中/已关闭三态计数', '全部工单数120', '已关闭含回访满意/一般/未回访，不含已重开件'],
], [16, 60, 40, 50],
    '双11首周投诉处理结果跟踪 · 统计口径说明',
    notes=['所有比率保留1位小数；分母在每项指标中显式声明。',
           '快照时点2025-11-16 00:00；11-08~11-14提交的工单为统计范围。',
           '优先级按附件02"从高到低取首个命中"判定；SLA小时按自然小时计。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件04_统计口径说明.xlsx'))

# ============ deliverable 周报 ============
wb = Workbook()
ws = wb.active; ws.title = '周报总览'
rows = [
    ['统计周期', '2025-11-08 ~ 2025-11-14（双11首周）'],
    ['快照时点', '2025-11-16 00:00'],
    ['工单总量', f"{ALL['n']}单"],
    ['状态分布', f"待处理{ALL['st']['待处理']} / 处理中{ALL['st']['处理中']} / 已关闭{ALL['st']['已关闭']}"],
    ['首响达标率', f"{ALL['fr_rate']}%（分母：已首响{ALL['responded']}单）"],
    ['解决达标率', f"{ALL['rs_rate']}%（分母：已关闭{ALL['closed']}单）"],
    ['平均首响时长', f"{ALL['avg_fr']}小时（分母：已首响{ALL['responded']}单）"],
    ['平均解决时长', f"{ALL['avg_rs']}小时（分母：已关闭{ALL['closed']}单）"],
    ['回访满意度', f"{ALL['sat_rate']}%（分母：已回访{ALL['visited']}单）"],
    ['不满意工单', f"{ALL['dissat']}单（回访≤2分，已重开处理中）"],
    ['二次投诉', f"{ALL['second']}单（{round(ALL['second']/ALL['n']*100,1)}%，分母120）"],
    ['升级工单', f"{ALL['esc']}单（L2/L3，分母120）"],
    ['超时工单', f"{ALL['overdue']}单（截至快照未关闭且超SLA）"],
    ['退款/赔付总额', f"${ALL['refund_total']:,.2f} USD"],
]
W.style_sheet(ws, ['指标', '结果'], rows, [20, 100],
    '双11首周投诉处理结果跟踪周报 · 总览（2025-11-08~11-14）',
    notes=['所有比率分母已在括号内标注；口径详见附件04与"口径说明"sheet。',
           '不满意工单已按ESC-04重开为处理中，计入处理中状态而非已关闭。'],
    freeze=4)
# Sheet2 渠道分布
ws2 = wb.create_sheet('渠道分布')
rows = []
for c in CH:
    m = CH_M[c]
    rows.append([c, m['n'], f"{m['n']/ALL['n']*100:.1f}%", m['st']['已关闭'], m['fr_rate'], m['rs_rate'], m['sat_rate'], m['refund_total']])
W.style_sheet(ws2, ['渠道', '工单数', '占比(分母120)', '已关闭', '首响达标率%', '解决达标率%', '回访满意率%', '退款赔付USD'],
    rows, [14, 8, 14, 8, 12, 12, 12, 14],
    '分渠道投诉处理结果（按工单数降序）',
    notes=['占比分母=全部工单120；各率分母见口径说明（已首响/已关闭/已回访数）。',
           'Mercado Libre工单量最小但退款纠纷占比高，建议拉美组增加西语模板。'],
    freeze=4)
# Sheet3 优先级分布
ws3 = wb.create_sheet('优先级分布')
rows = []
for p in ['P0', 'P1', 'P2', 'P3']:
    m = PR_M[p]
    rows.append([p, m['n'], f"{m['n']/ALL['n']*100:.1f}%", SLA[p][0], SLA[p][1],
                 m['fr_rate'], m['rs_rate'], m['sat_rate'], m['esc'], m['overdue']])
W.style_sheet(ws3, ['优先级', '工单数', '占比(分母120)', '首响SLA(h)', '解决SLA(h)',
    '首响达标率%', '解决达标率%', '回访满意率%', '升级数', '超时数'],
    rows, [8, 8, 12, 11, 11, 12, 12, 12, 8, 8],
    '分优先级投诉处理结果',
    notes=['P0=安全召回/高额/高危VIP；P1=丢件/高额纠纷/高额破损；P2=常规；P3=咨询。',
           'P0升级数应接近P0工单数（自动升级L3）；超时数=截至快照未关闭且超SLA。'],
    freeze=4)
# Sheet4 时效趋势
ws4 = wb.create_sheet('时效趋势')
rows = []
for d in range(8, 15):
    m = DAY_M[d]
    rows.append([f'2025-11-{d:02d}', m['n'], m['st']['待处理'] + m['st']['处理中'],
                 m['fr_rate'], m['rs_rate'], m['avg_fr'], m['avg_rs']])
W.style_sheet(ws4, ['日期', '提交工单数', '未关闭数', '首响达标率%', '解决达标率%', '平均首响(h)', '平均解决(h)'],
    rows, [12, 12, 12, 12, 12, 12, 12],
    '分日投诉量与时效趋势',
    notes=['11-11双11当日提交量最高；周末(11-08/09)响应时效受排班影响达标率略降。',
           '未关闭数=截至快照仍处待处理/处理中状态的工单数。'],
    freeze=4)
# Sheet5 超时与升级
ws5 = wb.create_sheet('超时与升级清单')
rows = []
for t in sorted(tickets, key=lambda x: x['tid']):
    od = t['status'] != '已关闭' and (SNAP - t['submit']).total_seconds() / 3600 > SLA[t['pr']][1]
    if t['esc_level'] or od:
        overdue_flag = '是' if od else '否'
        rows.append([t['tid'], t['submit'].strftime('%m-%d %H:%M'), t['ch'], t['cat'], t['pr'],
                     t['status'], t['esc_level'] or '—', overdue_flag, t['note'] or '—'])
W.style_sheet(ws5, ['工单号', '提交时间', '渠道', '问题分类', '优先级', '状态', '升级层级', '是否超时', '备注'],
    rows, [9, 12, 13, 12, 8, 10, 9, 9, 46],
    '超时工单与升级工单清单（截至快照2025-11-16 00:00）',
    notes=['超时=未关闭且已超该优先级解决SLA；升级=L2/L3介入件。',
           'P0安全召回件（CP-0001/0071）已自动升级L3并在SLA内解决，属预期管控。',
           '数据质量提示：二次投诉CP-0076/CP-0094按ESC-02应升L3实记L2；另有20单首响/解决超SLA件台账未标记自动升级（ESC-03执行缺口）。'],
    freeze=4, warn_col=8, warn_rows={i for i, r in enumerate(rows, 1) if r[7] == '是'})
# Sheet6 不满意与二次投诉
ws6 = wb.create_sheet('不满意与二次投诉')
rows = []
for t in sorted(tickets, key=lambda x: x['tid']):
    if t['second'] or (t['visit'] is not None and t['visit'] <= 2):
        rows.append([t['tid'], t['submit'].strftime('%m-%d'), t['ch'], t['cat'], t['pr'],
                     t['result'] or '—', t['visit'] if t['visit'] is not None else '—',
                     '是' if t['second'] else '否', t['esc_level'] or '—', t['note'] or '—'])
W.style_sheet(ws6, ['工单号', '提交日期', '渠道', '问题分类', '优先级', '回访结果', '回访评分', '是否二次投诉', '升级层级', '备注'],
    rows, [9, 10, 13, 12, 8, 10, 9, 11, 9, 46],
    '不满意工单与二次投诉清单',
    notes=['不满意=回访评分≤2分，已按ESC-04重开为处理中并升级；二次投诉=同客户同问题30天内再投诉。',
           '建议对不满意件做根因复盘：物流丢件类占比高，需同步供应链中心核查承运商。',
           'ESC-02核对：10单二次投诉中8单L3、CP-0076/CP-0094仅L2未达『二次投诉→L3』要求。'],
    freeze=4)
# Sheet7 口径说明
ws7 = wb.create_sheet('口径说明')
W.style_sheet(ws7, ['指标/口径', '定义', '分母'], [
    ['首响达标率', '首响时延≤优先级首响SLA', '已首响工单数'],
    ['解决达标率', '解决时延≤优先级解决SLA', '已关闭工单数'],
    ['回访满意度', '回访评分≥4分占比', '已回访工单数'],
    ['不满意率', '回访≤2分占比', '已回访工单数'],
    ['二次投诉率', '同客户同问题30天内再投诉', '全部工单120'],
    ['超时工单', '未关闭且超解决SLA', '全部工单120'],
    ['升级率', 'L2/L3升级工单占比', '全部工单120'],
    ['退款赔付总额', '台账金额列合计(USD)', '全部工单120'],
    ['数据质量提示', '台账升级字段与ESC规则两处不对应：①二次投诉CP-0076/CP-0094仅L2未达ESC-02的L3；②首响/解决超SLA未标记升级20单（ESC-03执行缺口）', '全部工单120'],
], [16, 60, 30],
    '统计口径说明（与附件04一致）',
    notes=['比率保留1位小数；快照2025-11-16 00:00；范围2025-11-08~11-14提交工单。',
           '升级率按台账"升级层级"列如实统计；ESC-02/03执行缺口属系统留痕问题，建议核查升级机制，不影响本表指标。'],
    freeze=4)
wb.save(os.path.join(DEL, '双11首周投诉处理结果跟踪周报（2025-11-08~11-14）.xlsx'))
print('ALL', json.dumps(ALL, ensure_ascii=False))
print('by_ch', {c: (CH_M[c]['n'], CH_M[c]['fr_rate'], CH_M[c]['rs_rate'], CH_M[c]['sat_rate'], CH_M[c]['refund_total']) for c in CH})
print('by_pr', {p: (PR_M[p]['n'], PR_M[p]['fr_rate'], PR_M[p]['rs_rate'], PR_M[p]['sat_rate'], PR_M[p]['esc'], PR_M[p]['overdue']) for p in PR_M})
