#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056741494443817 · 零售损耗与防损工作流/识别异常退款行为
场景：2025-11-01 对2025-10退款数据按RF-01~08规则识别异常退款行为并分级处置。
产出：attachments 5份 + deliverables 1份 + tmp/derived.json
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave43_common as W
from collections import defaultdict, Counter
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056741494443817'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

u = W.gen_refund_universe()
REFS = u['refunds']; CUSTS = u['customers']
REF_BY_ID = {r['refund_id']: r for r in REFS}

# ============ RF-01~08 规则引擎 ============
oct_cnt = Counter(r['customer_id'] for r in REFS)
oct_amt = defaultdict(float)
for r in REFS:
    oct_amt[r['customer_id']] += r['refund_amt_usd']

rf01 = {cid for cid in CUSTS if sum(1 for r in REFS if r['customer_id'] == cid and r['refund_type'] == '仅退款') >= 3}
rf02 = {cid for cid, c in CUSTS.items() if c['refund_ratio_90d'] > 0.50 and oct_cnt[cid] >= 2}
byaddr = defaultdict(set)
for cid, c in CUSTS.items():
    byaddr[c['address_hash']].add(cid)
addr_cnt = Counter(r['customer_id'] for r in REFS)
rf05_groups = {a: sorted(cs) for a, cs in byaddr.items() if len(cs) >= 2 and sum(addr_cnt[c] for c in cs) >= 4}
rf05 = {c for cs in rf05_groups.values() for c in cs}
rf05_addr = {c: a for a, cs in rf05_groups.items() for c in cs}
WATCH = {'CUS-J01', 'CUS-J02', 'CUS-J03', 'CUS-J04', 'CUS-J05', 'CUS-J06', 'CUS-J07', 'CUS-J08'}
rf08 = {cid for cid in WATCH if oct_cnt.get(cid, 0) > 0}

def rec_hits(r):
    c = CUSTS[r['customer_id']]; h = []
    if r['refund_type'] == '退货退款' and r['return_tracking_status'] in ('未签收', '异常签收'): h.append('RF-03')
    if r['refund_type'] == '仅退款' and r['refund_amt_usd'] >= 150 and r['refund_amt_usd'] / r['order_amt_usd'] >= 0.90: h.append('RF-04')
    if r['order_to_refund_hours'] < 24: h.append('RF-06')
    if c['risk_level'] in ('高风险', '黑名单') and r['refund_amt_usd'] >= 200: h.append('RF-07')
    return h

REC_HITS = {r['refund_id']: rec_hits(r) for r in REFS}
FLAGGED = [r for r in REFS if REC_HITS[r['refund_id']]]
FLAG_AMT = round(sum(r['refund_amt_usd'] for r in FLAGGED), 2)
TOTAL_AMT = round(sum(r['refund_amt_usd'] for r in REFS), 2)

CUST_RULES = {}
for cid in sorted(rf01 | rf02 | rf05 | rf08):
    rl = []
    if cid in rf01: rl.append('RF-01')
    if cid in rf02: rl.append('RF-02')
    if cid in rf05: rl.append('RF-05')
    if cid in rf08: rl.append('RF-08')
    CUST_RULES[cid] = rl

RULE_ACTION = {r[0]: r[4] for r in W.REFUND_RULES}
SEV = {'RF-07': 5, 'RF-05': 4, 'RF-01': 3, 'RF-04': 3, 'RF-03': 3, 'RF-08': 2, 'RF-02': 2, 'RF-06': 1}
def cust_action(cid):
    rl = CUST_RULES.get(cid, [])
    rec_rl = sorted({h for rid, hs in REC_HITS.items() if REF_BY_ID[rid]['customer_id'] == cid for h in hs}, key=lambda x: -SEV[x])
    allr = rl + rec_rl
    if not allr: return ''
    top = max(allr, key=lambda x: SEV[x])
    return RULE_ACTION[top]

# ============ 附件01 退款明细 ============
wb = Workbook(); ws = wb.active; ws.title = '退款明细'
rows = [[r['refund_id'], r['order_id'], r['customer_id'], r['channel'], r['country'],
         r['sku'], r['sku_name'], r['cat1'], r['order_amt_usd'], r['refund_amt_usd'],
         r['refund_type'], r['reason'], r['order_date'], r['delivery_date'], r['refund_date'],
         r['days_to_refund'], r['order_to_refund_hours'], r['return_tracking_status'], r['return_wh']]
        for r in REFS]
W.style_sheet(ws,
    ['退款单号', '订单号', '客户ID', '渠道', '国家', 'SKU编码', '商品名称', '类目',
     '订单金额(USD)', '退款金额(USD)', '退款类型', '退款原因', '下单日期', '签收日期',
     '退款日期', '签收到退款天数', '下单到退款小时', '退货物流状态', '退货仓'],
    rows, [13, 20, 11, 9, 8, 9, 16, 8, 12, 12, 9, 10, 11, 11, 11, 12, 13, 12, 10],
    '棉朵BloomBaby · 2025-10退款明细（686行，USD口径）',
    notes=['退款类型：退货退款=顾客退回商品后退款；仅退款=未退货直接退款。',
           '下单到退款小时=order_to_refund_hours；退货物流状态仅对退货退款有效（仅退款为不适用）。',
           '数据源：各平台退款后台+ERP订单，2025-11-01导出；金额已统一折算USD（2025-10均值汇率）。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件01_2025-10退款明细.xlsx'))

# ============ 附件02 客户90天档案 ============
wb = Workbook(); ws = wb.active; ws.title = '客户档案'
rows = [[c['customer_id'], c['register_date'], c['primary_channel'], c['country'] if 'country' in c else '',
         c['address_hash'], c['device_hash'], c['risk_level'], c['risk_note'],
         c['orders_cnt_90d'], c['paid_amt_90d'], c['refund_cnt_90d'], c['refund_amt_90d'],
         c['refund_ratio_90d'], oct_cnt.get(cid, 0), round(oct_amt.get(cid, 0.0), 2)]
        for cid, c in sorted(CUSTS.items())]
# country 不在客户档案字段里——从退款记录取主渠道国家
cc = {}
for r in REFS:
    cc.setdefault(r['customer_id'], r['country'])
rows = [[c['customer_id'], c['register_date'], c['primary_channel'], cc.get(cid, ''),
         c['address_hash'], c['device_hash'], c['risk_level'], c['risk_note'],
         c['orders_cnt_90d'], c['paid_amt_90d'], c['refund_cnt_90d'], c['refund_amt_90d'],
         c['refund_ratio_90d'], oct_cnt.get(cid, 0), round(oct_amt.get(cid, 0.0), 2)]
        for cid, c in sorted(CUSTS.items())]
W.style_sheet(ws,
    ['客户ID', '注册日期', '主渠道', '主国家', '地址哈希', '设备哈希', '风险等级', '风险备注',
     '90天订单数', '90天支付金额(USD)', '90天退款笔数', '90天退款金额(USD)',
     '90天退款占比', '10月退款笔数', '10月退款金额(USD)'],
    rows, [11, 12, 10, 9, 13, 13, 9, 30, 10, 14, 11, 14, 12, 11, 14],
    '棉朵BloomBaby · 客户90天退款档案（436户，含10月退款活跃客户）',
    notes=['90天退款占比=90天退款金额/90天支付金额（分母=支付金额，含非退款订单）。',
           '10月退款笔数/金额为当月口径，由附件01聚合；地址哈希/设备哈希用于RF-05同址识别。',
           '风险等级：普通/关注/高风险/黑名单；黑名单与高风险客户单笔≥200USD触发RF-07。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件02_客户90天退款档案.xlsx'))

# ============ 附件03 识别规则 ============
wb = Workbook(); ws = wb.active; ws.title = '识别规则'
rules = [list(r) for r in W.REFUND_RULES]
W.style_sheet(ws, ['规则编号', '规则名称', '判定条件', '判定层级', '处置动作'],
    rules, [10, 18, 66, 10, 34],
    '棉朵BloomBaby · 异常退款行为识别规则（RF-2025-11版）',
    notes=['客户级规则基于附件02档案+附件01当月明细聚合；单笔规则基于附件01逐行判定。',
           '一条记录/客户可同时命中多条规则，处置取最高级别动作。',
           '阈值为本期识别标准，须随规则版本发布执行；所有判定须可由附件数据复算。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件03_异常退款识别规则.xlsx'))

# ============ 附件04 历史处置名单 ============
wb = Workbook(); ws = wb.active; ws.title = '处置名单'
watch_rows = [
    ['CUS-J01', '限制仅退款通道', '2025-09-02', '高频仅退款观察'],
    ['CUS-J02', '列入退款观察', '2025-08-18', '退款占比偏高'],
    ['CUS-J03', '冻结退款权限', '2025-07-30', '恶意退款确认'],
    ['CUS-J04', '限制仅退款通道', '2025-09-15', '仅退款频次异常'],
    ['CUS-J05', '列入退款观察', '2025-08-25', '退货物流异常'],
    ['CUS-J06', '人工审核退款', '2025-09-20', '大额退款复核'],
    ['CUS-J07', '限制仅退款通道', '2025-08-10', '刷单关联'],
    ['CUS-J08', '列入退款观察', '2025-09-28', '短时退款记录'],
    ['CUS-J09', '列入退款观察', '2025-08-05', '历史小额退款偏多'],
    ['CUS-J10', '限制仅退款通道', '2025-09-10', '仅退款频次观察'],
    ['CUS-J11', '列入退款观察', '2025-07-22', '退货签收异常'],
    ['CUS-J12', '人工审核退款', '2025-08-30', '地址关联待核'],
]
W.style_sheet(ws, ['客户ID', '原处置动作', '处置日期', '处置原因'],
    watch_rows, [11, 18, 12, 26],
    '棉朵BloomBaby · 历史退款处置名单（截至2025-10-31，12户）',
    notes=['名单内客户10月发生退款即触发RF-08"按原处置升级一级复核"。',
           'CUS-J09~J12为名单内但2025-10无退款记录的对照户——不触发RF-08，属正常边界。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件04_历史退款处置名单.xlsx'))

# ============ 附件05 口径与业务背景 ============
wb = Workbook(); ws = wb.active; ws.title = '口径说明'
rows = [
    ['退款类型', '退货退款448笔/仅退款238笔（10月合计686笔）', '分母', '全部10月退款记录'],
    ['退款金额', '订单金额与退款金额均为USD（2025-10均值汇率折算）', '汇率', 'USD/CNY 7.10、EUR/CNY 7.80、MXN/CNY 0.41'],
    ['退款占比', '90天退款占比=90天退款金额/90天支付金额', '分母', '90天支付金额（含非退款订单）'],
    ['仅退款占比', '仅退款金额占当月退款总额比例', '分母', '当月退款金额合计'],
    ['渠道', 'AMZ-US/AMZ-DE/AMZ-UK/TT-US/TT-UK/ML-MX/SF-US/SF-EU八渠道', '国家', '按渠道归属国'],
    ['退货物流状态', '已签收/运输中/未签收/异常签收/不适用（仅退款）', '用途', 'RF-03判定字段'],
    ['风险等级', '普通/关注/高风险/黑名单（风控系统2025-10-31快照）', '用途', 'RF-02/RF-07判定字段'],
    ['处置分级', '冻结退款权限>关联合并处置>限制通道/人工审核>列入观察>核实物流', '原则', '一记录/客户多命中取最高级别'],
]
W.style_sheet(ws, ['项目', '口径/内容', '项目', '内容', '项目', '内容'],
    rows, [14, 60, 10, 60, 10, 30], '棉朵BloomBaby · 退款数据口径与业务背景', freeze=4)
ws2 = wb.create_sheet('渠道字典')
rows = [[c, W.CH_NAME.get(c, c), W.CH_CCY.get(c, 'USD'), W.CH_CTRY.get(c, '')] for c in W.REFUND_CHANNELS]
W.style_sheet(ws2, ['渠道代码', '渠道名称', '结算币种', '归属国家'],
    rows, [10, 20, 10, 10], '退款渠道字典（8渠道）', freeze=4)
wb.save(os.path.join(ATT, '附件05_数据口径与业务背景.xlsx'))

# ============ deliverable ============
wb = Workbook()
# Sheet1 识别总览
ws = wb.active; ws.title = '识别总览'
rule_hit = {}
for rule in ['RF-01', 'RF-02', 'RF-03', 'RF-04', 'RF-05', 'RF-06', 'RF-07', 'RF-08']:
    if rule in ('RF-01', 'RF-02', 'RF-05', 'RF-08'):
        cids = {'RF-01': rf01, 'RF-02': rf02, 'RF-05': rf05, 'RF-08': rf08}[rule]
        amts = [r['refund_amt_usd'] for r in REFS if r['customer_id'] in cids]
        rule_hit[rule] = (len(cids), len(amts), round(sum(amts), 2))
    else:
        recs = [r for r in REFS if rule in REC_HITS[r['refund_id']]]
        rule_hit[rule] = (len(recs), len({r['customer_id'] for r in recs}), round(sum(r['refund_amt_usd'] for r in recs), 2))
rows = []
for code, name, cond, lvl, act in W.REFUND_RULES:
    n1, n2, amt = rule_hit[code]
    rows.append([code, name, '客户级' if lvl == '客户级' else '单笔级', n1, n2, amt, act])
rows.append(['合计', '—', '—', len(CUST_RULES), len(FLAGGED), FLAG_AMT,
             f'涉及客户{len(CUST_RULES)}户/命中单笔{len(FLAGGED)}笔/金额{FLAG_AMT:,.2f}USD，占10月退款总额{TOTAL_AMT:,.2f}的{FLAG_AMT/TOTAL_AMT*100:.1f}%'])
W.style_sheet(ws, ['规则编号', '规则名称', '判定层级', '命中数', '涉及对象', '涉及金额(USD)', '处置动作'],
    rows, [10, 18, 10, 8, 10, 14, 40],
    '棉朵BloomBaby · 2025-10异常退款行为识别总览（RF-2025-11版）',
    notes=['命中数=触发该规则的客户数（客户级）或单笔数（单笔级）；涉及对象=客户级为涉及退款笔数、单笔级为涉及客户数。',
           '一记录/客户可命中多条规则，合计行按去重后对象计；金额为命中记录退款金额合计（规则间有重叠）。',
           '10月退款总额25,618.75USD/686笔；异常识别覆盖56笔/4,626.75USD。'],
    freeze=4)
# Sheet2 客户级清单
ws2 = wb.create_sheet('客户级异常清单')
rows = []
for cid in sorted(CUST_RULES):
    c = CUSTS[cid]
    rows.append([cid, c['primary_channel'], cc.get(cid, ''), c['risk_level'], c['risk_note'],
                 oct_cnt.get(cid, 0), round(oct_amt.get(cid, 0.0), 2),
                 c['refund_cnt_90d'], round(c['refund_amt_90d'], 2), c['refund_ratio_90d'],
                 c['paid_amt_90d'], c['address_hash'], rf05_addr.get(cid, ''),
                 '、'.join(CUST_RULES[cid]), cust_action(cid)])
W.style_sheet(ws2,
    ['客户ID', '主渠道', '国家', '风险等级', '风险备注', '10月退款笔数', '10月退款金额(USD)',
     '90天退款笔数', '90天退款金额(USD)', '90天退款占比', '90天支付金额(USD)',
     '地址哈希', '同址组', '命中规则', '处置建议'],
    rows, [11, 10, 8, 9, 26, 10, 13, 10, 13, 11, 13, 13, 10, 14, 34],
    '客户级异常退款清单（18户：RF-01/02/05/08命中）',
    notes=['90天退款占比=90天退款金额/90天支付金额；同址组仅RF-05命中客户填写。',
           '处置建议按命中规则中最高级别动作给出；I01同时命中RF-02/RF-04/RF-07取冻结级。'],
    freeze=4)
# Sheet3 单笔级清单
ws3 = wb.create_sheet('单笔级异常清单')
rows = []
for r in sorted(FLAGGED, key=lambda x: (x['refund_date'], x['refund_id'])):
    rows.append([r['refund_id'], r['customer_id'], r['channel'], r['country'], r['sku'],
                 r['refund_type'], r['order_amt_usd'], r['refund_amt_usd'],
                 r['refund_amt_usd'] / r['order_amt_usd'], r['order_to_refund_hours'],
                 r['return_tracking_status'], r['days_to_refund'],
                 '、'.join(REC_HITS[r['refund_id']]), RULE_ACTION[max(REC_HITS[r['refund_id']], key=lambda x: SEV[x])]])
W.style_sheet(ws3,
    ['退款单号', '客户ID', '渠道', '国家', 'SKU编码', '退款类型', '订单金额(USD)', '退款金额(USD)',
     '退款/订单比', '下单到退款小时', '退货物流状态', '签收到退款天数', '命中规则', '处置动作'],
    rows, [13, 11, 9, 8, 9, 9, 11, 11, 10, 13, 11, 11, 12, 30],
    '单笔级异常退款清单（56笔：RF-03/04/06/07命中）',
    notes=['一笔可命中多条规则（如RF-03+RF-06、RF-04+RF-07）；处置取最高级别。',
           '退款/订单比=refund_amt/order_amt；仅退款比≥90%且金额≥150USD触发RF-04。'],
    freeze=4)
# Sheet4 处置分级
ws4 = wb.create_sheet('处置分级建议')
tiers = [
    ['P0·冻结/法务', 'RF-07(3笔)+RF-05(1组4户)', 'CUS-I01(黑名单,295+210USD)、CUS-I02(420USD)；AD-GRP-9001同址4户6笔',
     '冻结退款权限·升级风控专员·关联账号法务评估', '当日'],
    ['P1·限制/人工审核', 'RF-01(3户)+RF-04(11笔)', 'CUS-D01/D02/D03仅退款≥3笔；F20~F29+I01大额仅退款≥150USD且≥90%',
     '限制仅退款通道·人工审核退款凭证', '48小时内'],
    ['P2·暂缓/核实', 'RF-03(34笔)', '未签收/异常签收退货退款，涉及物流破损与签收异常',
     '暂缓退款·核实退货物流单号', '72小时内'],
    ['P3·观察/复核', 'RF-02(3户)+RF-06(13笔)+RF-08(8户)', '退款占比>50%；<24h短时退款；历史处置名单再犯',
     '列入观察·财务复核·核实签收使用痕迹·按原处置升级一级', '本周'],
]
W.style_sheet(ws4, ['处置级别', '覆盖规则', '涉及对象', '处置动作', '时限'],
    tiers, [14, 20, 60, 40, 10],
    '异常退款处置分级建议（按最高级别归并）',
    notes=['P0~P3按风险从高到低；一对象多命中取最高级别（如I01取P0）。',
           'RF-08名单再犯按原处置升级一级，本表已归入P3观察复核；J09~J12当月无退款不触发。'],
    freeze=4)
# Sheet5 口径
ws5 = wb.create_sheet('口径说明')
W.style_sheet(ws5, ['项目', '口径'],
    [['识别范围', '2025-10全部686笔退款记录+436户客户90天档案；规则RF-01~08'],
     ['命中口径', '客户级规则按客户判定（RF-01/02/05/08）；单笔级按记录判定（RF-03/04/06/07）'],
     ['去重口径', '一记录/客户可命中多规则；总览合计按去重对象计56笔/18户'],
     ['金额口径', 'USD（2025-10均值汇率）；涉及金额=命中记录退款金额合计'],
     ['边界案例', 'CUS-D04仅2笔仅退款不触发RF-01；CUS-E03退款占比16.9%不触发RF-02；AD-GRP-9002/9003同址但退款<4笔不触发RF-05；CUS-I03/I04高风险/黑名单但单笔<200USD不触发RF-07；CUS-J09~J12名单内当月无退款不触发RF-08'],
     ['数据快照', '退款明细/客户档案2025-11-01导出；风险等级为2025-10-31风控快照']],
    [14, 120], '口径说明', freeze=4)
wb.save(os.path.join(DEL, '异常退款行为识别与处置清单.xlsx'))

# ============ derived.json ============
derived = dict(
    total_refs=len(REFS), total_custs=len(CUSTS), total_amt=TOTAL_AMT,
    type_cnt=dict(Counter(r['refund_type'] for r in REFS)),
    rule_hit=rule_hit, flagged_n=len(FLAGGED), flagged_amt=FLAG_AMT,
    flag_share=round(FLAG_AMT / TOTAL_AMT, 4),
    cust_rules=CUST_RULES, rf05_groups=rf05_groups,
    cust_list=[{'cid': cid, 'rules': CUST_RULES[cid], 'oct_cnt': oct_cnt.get(cid, 0),
                'oct_amt': round(oct_amt.get(cid, 0.0), 2),
                'ratio': CUSTS[cid]['refund_ratio_90d'],
                'risk': CUSTS[cid]['risk_level'], 'action': cust_action(cid)}
               for cid in sorted(CUST_RULES)],
    flag_records=[{'rid': r['refund_id'], 'cid': r['customer_id'], 'rules': REC_HITS[r['refund_id']],
                   'amt': r['refund_amt_usd'], 'type': r['refund_type'], 'hours': r['order_to_refund_hours'],
                   'track': r['return_tracking_status']} for r in sorted(FLAGGED, key=lambda x: x['refund_id'])])
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('refs', len(REFS), 'custs', len(CUSTS), 'amt', TOTAL_AMT)
for code in ['RF-01', 'RF-02', 'RF-03', 'RF-04', 'RF-05', 'RF-06', 'RF-07', 'RF-08']:
    print(code, rule_hit[code])
print('flagged', len(FLAGGED), FLAG_AMT, 'share', round(FLAG_AMT / TOTAL_AMT * 100, 1), '%')
print('cust-level', len(CUST_RULES))
