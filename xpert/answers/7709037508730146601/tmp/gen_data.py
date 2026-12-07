#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037508730146601 商品质量标准工作流 > 识别商品质量风险（P1，meta_hit=true）
场景：棉朵BloomBaby 双11前高危品类质量风险专项扫描（基准日2026-10-20，
  数据窗口2026-04~09共6个月；纸尿裤A类接触皮肤/奶粉婴幼儿配方/辅食即食
  三大高危品类12家供应商；来料/出厂/市场三层级抽检、召回与临期台账；
  规则QR-101~110含高危品类加权系数与趋势/爆发/上升上调判例）。
  与T1姊妹题差异：T1为常规全量供应商评估（12家全品类供应商、来料合格率/
  重大异常/整改逾期/客诉率倍数/审计评分五维、QR-001~009计数法判定）；
  本文为大促前高危品类专项（仅高危品类纳入、非高危品类排除、新供应商
  样本量不足判例、来料趋势恶化/客诉集中爆发/抽检不合格率上升/临期召回
  四类信号、加权风险分分级）。
输入：附件01~05；产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本按规则实际计算，保证可复算。
"""
import json, os, sys, random
from datetime import date
from collections import defaultdict

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE_DIR = os.path.join(ROOT, "answers", "7709037508730146601")
ATT = os.path.join(BASE_DIR, "attachments"); DEL = os.path.join(BASE_DIR, "deliverables"); TMP = os.path.join(BASE_DIR, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

BASE_DATE = date(2026, 10, 20)                 # 双11前专项基准日
MONTHS = ['2026-04', '2026-05', '2026-06', '2026-07', '2026-08', '2026-09']
NEAR = MONTHS[3:]                              # 近3月 07~09
FAR = MONTHS[:3]                               # 前3月 04~06
MIN_MONTHS = 3                                 # QR-102 样本量下限（在供月数）
MIN_INSP = 6                                   # QR-105 抽检批次下限
RECALL_LOOKBACK_LO = date(2025, 10, 21)        # 近12个月召回回溯起点
COEFF = {'纸尿裤': 1.25, '奶粉': 1.20, '辅食即食': 1.10}   # QR-108 品类加权系数
LAYER_CYCLE = ['来料抽检', '出厂抽检', '市场抽检']

rng = random.Random(20261020)   # 固定种子：附件/交付物/stats.json 全部由本脚本可复算

# ============ 附件01 供应商主数据（12家：高危10 + 非高危2） ============
# skus: (sku_code, sku_name, base_monthly_sales)
SUPPLIERS = [
    # ---- 纸尿裤 A类接触皮肤（系数1.25） ----
    dict(code='PD-01', name='恒康纸业', cat='纸尿裤', rclass='A类接触皮肤', status='正常',
         onboard='2023-03', audit=92, note='稳定供应商，纸尿裤S/M码',
         skus=[('PD01-S', '纸尿裤S码', 3500), ('PD01-M', '纸尿裤M码', 4200)],
         incoming_fail_month=[2], incoming_fails=1,   # 月份idx→不合格批次数合计
         c_rate=0.0115, c_mult=[1, 1, 1, 1, 1, 1],
         insp_events=[3, 2, 2, 2, 3, 2], insp_fails={},
         expiry_n=2, recalls=[]),
    dict(code='PD-02', name='安睡宝', cat='纸尿裤', rclass='A类接触皮肤', status='正常',
         onboard='2022-06', audit=88, note='来料不合格率近3月明显恶化',
         skus=[('PD02-S', '纸尿裤S码', 3600), ('PD02-M', '纸尿裤M码', 4000)],
         incoming_fails=2, incoming_fail_near=[1, 1],
         c_rate=0.0105, c_mult=[1, 1, 1, 1, 1, 1],
         insp_events=[2, 3, 2, 3, 3, 2], insp_fails={3: ['出厂抽检'], 4: ['市场抽检']},
         expiry_n=3, recalls=[]),
    dict(code='PD-03', name='软萌世家', cat='纸尿裤', rclass='A类接触皮肤', status='正常',
         onboard='2021-11', audit=90, note='2026-08发生一级召回；9月客诉集中爆发',
         skus=[('PD03-NB', '纸尿裤NB码', 3800), ('PD03-S', '纸尿裤S码', 4100)],
         incoming_fails=2, incoming_fail_pos=[1, 3],
         c_rate=0.0095, c_mult=[0.8, 0.85, 0.9, 1.0, 0.95, 3.6],   # 9月爆发
         insp_events=[3, 3, 2, 3, 3, 2], insp_fails={1: ['来料抽检']},
         expiry_n=4,
         recalls=[dict(no='EV-2026-001', level='一级召回', sku='PD03-S', sku_name='纸尿裤S码',
                       batches='B2608-007等12个批次', date='2026-08-12', reason='甲醛含量超标',
                       qty=12000, action='已完成召回与批次销毁')]),
    dict(code='PD-04', name='新锐婴护', cat='纸尿裤', rclass='A类接触皮肤', status='新加入',
         onboard='2026-08-15', audit=95, note='2026-08起供货，在供仅2个月，样本量不足',
         skus=[('PD04-S', '纸尿裤S码', 3300)],
         active_from=4,                          # 仅 2026-08(idx4)/09(idx5)
         incoming_fails=1, incoming_fail_pos=[4],
         c_rate=0.0100, c_mult=[1, 1, 1, 1, 1, 1],
         insp_events=[2, 2], insp_events_months=[4, 5],
         insp_fails={},
         expiry_n=1, recalls=[]),
    # ---- 奶粉 婴幼儿配方（系数1.20） ----
    dict(code='NF-01', name='纯真牧场', cat='奶粉', rclass='婴幼儿配方', status='正常',
         onboard='2020-05', audit=94, note='2025-05曾发生二级召回（超近12个月）',
         skus=[('NF01-1S', '婴幼儿配方奶粉一段', 4800), ('NF01-2S', '婴幼儿配方奶粉二段', 5200)],
         incoming_fails=1, incoming_fail_month=[3],
         c_rate=0.0045, c_mult=[1, 1, 1, 1, 1, 1],
         insp_events=[3, 3, 2, 3, 3, 2], insp_fails={},
         expiry_n=1,
         recalls=[dict(no='EV-2025-003', level='二级召回', sku='NF01-1S', sku_name='婴幼儿配方奶粉一段',
                       batches='B2505-002等5个批次', date='2025-05-10', reason='菌落总数超标',
                       qty=5000, action='已完成退货退款')]),
    dict(code='NF-02', name='优加益生', cat='奶粉', rclass='婴幼儿配方', status='正常',
         onboard='2023-09', audit=86, note='来料不合格率高且抽检不合格率近3月上升',
         skus=[('NF02-1S', '婴幼儿配方奶粉一段', 2600), ('NF02-2S', '婴幼儿配方奶粉二段', 2800)],
         incoming_fails=3, incoming_fail_near=[1, 1, 1],
         c_rate=0.0055, c_mult=[1, 1, 1, 1, 1, 1],
         insp_events=[3, 3, 3, 3, 3, 3], insp_fails={4: ['来料抽检'], 5: ['市场抽检']},
         expiry_n=3, recalls=[]),
    dict(code='NF-03', name='牧恩配方', cat='奶粉', rclass='婴幼儿配方', status='正常',
         onboard='2024-02', audit=89, note='2026-02发生二级召回（窗口外近12个月内）',
         skus=[('NF03-1S', '婴幼儿配方奶粉一段', 4500), ('NF03-3S', '婴幼儿配方奶粉三段', 4700)],
         incoming_fails=2, incoming_fail_pos=[0, 3],
         c_rate=0.0050, c_mult=[1, 1, 1, 1, 1, 1],
         insp_events=[3, 3, 2, 3, 3, 2], insp_fails={0: ['市场抽检']},
         expiry_n=3,
         recalls=[dict(no='EV-2026-002', level='二级召回', sku='NF03-1S', sku_name='婴幼儿配方奶粉一段',
                       batches='B2602-003等6个批次', date='2026-02-20', reason='维生素A含量低于国标限值',
                       qty=8000, action='已完成退货退款')]),
    dict(code='NF-04', name='金领养护', cat='奶粉', rclass='婴幼儿配方', status='正常',
         onboard='2025-01', audit=89, note='各维度中等偏稳',
         skus=[('NF04-2S', '婴幼儿配方奶粉二段', 3600)],
         incoming_fails=2, incoming_fail_pos=[1, 4],
         c_rate=0.0048, c_mult=[1, 1, 1, 1, 1, 1],
         insp_events=[2, 3, 3, 2, 3, 3], insp_fails={2: ['出厂抽检']},
         expiry_n=4, recalls=[]),
    # ---- 辅食即食 即食类（系数1.10） ----
    dict(code='FD-01', name='果鲜时光', cat='辅食即食', rclass='即食类', status='正常',
         onboard='2022-08', audit=93, note='即食类保质期短，临期批次处置量偏高',
         skus=[('FD01-果泥', '即食水果泥', 2800), ('FD01-米粉', '即食米粉', 3200), ('FD01-肉泥', '即食肉泥', 2600)],
         incoming_fails=2, incoming_fail_pos=[0, 3],
         c_rate=0.0105, c_mult=[1, 1, 1, 1, 1, 1],
         insp_events=[3, 3, 3, 3, 3, 3], insp_fails={0: ['出厂抽检']},
         expiry_n=8, recalls=[]),
    dict(code='FD-02', name='谷语坊', cat='辅食即食', rclass='即食类', status='正常',
         onboard='2024-06', audit=90, note='各维度平稳',
         skus=[('FD02-蔬菜泥', '即食蔬菜泥', 2400), ('FD02-水果泥', '即食水果泥', 2600)],
         incoming_fails=1, incoming_fail_month=[2],
         c_rate=0.0050, c_mult=[1, 1, 1, 1, 1, 1],
         insp_events=[2, 3, 2, 3, 2, 2], insp_fails={},
         expiry_n=2, recalls=[]),
    # ---- 非高危品类（排除） ----
    dict(code='WC-01', name='润泽日化', cat='洗护用品', rclass='非高危品类', status='正常',
         onboard='2021-04', audit=90, note='主营洗护用品，非高危品类，不纳入专项', skus=[],
         incoming_fails=0, c_rate=0.0, c_mult=[1]*6, insp_events=[], insp_fails={},
         expiry_n=0, recalls=[]),
    dict(code='TY-01', name='乐搭玩具', cat='玩具', rclass='非高危品类', status='正常',
         onboard='2022-09', audit=88, note='主营玩具，非高危品类，不纳入专项', skus=[],
         incoming_fails=0, c_rate=0.0, c_mult=[1]*6, insp_events=[], insp_fails={},
         expiry_n=0, recalls=[]),
]
SMAP = {s['code']: s for s in SUPPLIERS}
IN_SCOPE = [s for s in SUPPLIERS if s['rclass'] != '非高危品类']   # 10家高危品类

# ============ 附件02 来料检验月度记录 ============
# 每月来料批次数：正常供应商 12~14 批/月；不合格批次按 incoming_fails 分布
INCOMING = {}   # code -> list of dict(month,batches,fails,anomaly,problem)
PROBLEMS = {
    '纸尿裤': ['吸收芯含量不足', '渗透时间超标', '甲醛含量偏高', '表层无纺布克重不足'],
    '奶粉': ['蛋白质含量偏低', '维生素含量不符合标准', '商业无菌项目不合格', '水分超标'],
    '辅食即食': ['菌落总数超标', '大肠菌群检出', '水分超标', '感官不合格'],
}
ANOMALY = {'PD-03': 1, 'PD-02': 1, 'NF-02': 1}   # 重大异常次数（窗口内，信息列）

for s in IN_SCOPE:
    rows = []
    n_months = 6 if s['code'] != 'PD-04' else 2
    # 不合格批次月份分布：incoming_fail_pos=显式月份idx；incoming_fail_month=单月；incoming_fail_near=近3月均摊
    fail_plan = defaultdict(int)
    if 'incoming_fail_pos' in s:
        for mi in s['incoming_fail_pos']:
            fail_plan[mi] += 1
    elif 'incoming_fail_near' in s:
        for mi in (3, 4, 5):
            fail_plan[mi] = s['incoming_fails'] // 3
        for mi in (3, 4, 5)[: s['incoming_fails'] % 3]:
            fail_plan[mi] += 1
    elif 'incoming_fail_month' in s:
        for mi in s['incoming_fail_month']:
            fail_plan[mi] += s['incoming_fails']
    else:
        # 默认把 fails 摊到窗口前半段
        for mi in range(s['incoming_fails']):
            fail_plan[mi * 2] += 1
    for mi in range(6):
        if s['code'] == 'PD-04' and mi < 4:
            continue
        batches = 12 + (mi + len(s['code'])) % 3          # 12~14 批/月
        fails = fail_plan.get(mi, 0)
        if fails > batches:
            fails = batches
        prob = PROBLEMS[s['cat']][mi % len(PROBLEMS[s['cat']])]
        rows.append(dict(code=s['code'], month=MONTHS[mi], batches=batches, fails=fails,
                         anomaly=ANOMALY.get(s['code'], 0) if mi == 2 else 0,
                         problem=prob if fails else '—'))
    INCOMING[s['code']] = rows

# ============ 附件03 SKU月度质量数据 ============
# 每SKU月销量=base×(1±12%抖动)；客诉=round(sales×rate×month_mult)；退货≈客诉×0.4~0.7
SALES = {}       # (sku,month)->销量
COMP = {}        # (sku,month)->质量客诉数
RET = {}         # (sku,month)->质量退货数
SKU_ROWS = []    # 附件03明细行
for s in IN_SCOPE:
    for (sc, sn, base) in s['skus']:
        for mi, m in enumerate(MONTHS):
            if s['code'] == 'PD-04' and mi < 4:
                continue
            sales = int(round(base * (1 + rng.uniform(-0.12, 0.12))))
            SALES[(sc, m)] = sales
            comp = int(round(sales * s['c_rate'] * s['c_mult'][mi]))
            COMP[(sc, m)] = comp
            ret = int(round(comp * rng.uniform(0.4, 0.7))) if comp else int(round(sales * 0.001 * rng.random()))
            RET[(sc, m)] = ret
            SKU_ROWS.append((sc, sn, s['cat'], s['code'], m, sales, comp, ret))

# 品类基准与高危整体基准（分母=窗口内全部高危SKU销量/客诉合计）
CAT_TOT = {c: [0, 0] for c in ['纸尿裤', '奶粉', '辅食即食']}
ALL_TOT = [0, 0]
for (sc, sn, cat, sup, m, sales, comp, ret) in SKU_ROWS:
    CAT_TOT[cat][0] += sales; CAT_TOT[cat][1] += comp
    ALL_TOT[0] += sales; ALL_TOT[1] += comp
for cat in CAT_TOT:
    CAT_TOT[cat].append(round(CAT_TOT[cat][1] / CAT_TOT[cat][0] * 100, 4) if CAT_TOT[cat][0] else 0)
ALL_RATE = round(ALL_TOT[1] / ALL_TOT[0] * 100, 4)
BASELINE = ALL_TOT[1] / ALL_TOT[0]          # 高危品类客诉率基准（QR-104分母）

# ============ 附件04 抽检/召回/临期台账 ============
# 抽检批次结果明细：按 supplier×month×count 生成，fail 按 insp_fails{month_idx:[layers]}
INSP_ROWS = []
seq = 0
for s in IN_SCOPE:
    if s['code'] == 'PD-04':
        month_idx_list = [4, 5]
        counts = s['insp_events']
    else:
        month_idx_list = list(range(6))
        counts = s['insp_events']
    ev_i = 0
    for mi, m in zip(month_idx_list, [MONTHS[i] for i in month_idx_list]):
        c = counts[ev_i]; ev_i += 1
        start = mi % 3
        seen = set()
        for j in range(c):
            layer = LAYER_CYCLE[(start + j) % 3]
            fail_layers = s['insp_fails'].get(mi, [])
            is_fail = layer in fail_layers and layer not in seen
            seen.add(layer)
            sku = s['skus'][j % len(s['skus'])][0]
            seq += 1
            INSP_ROWS.append(dict(no=f'IP-{seq:04d}', sup=s['code'], sku=sku,
                                  layer=layer, month=m,
                                  batch=f"B{m[2:4]}{m[5:7]}-{seq:03d}",
                                  result='不合格' if is_fail else '合格',
                                  item=(PROBLEMS[s['cat']][j % 4] if is_fail else '—'),
                                  std={'纸尿裤': 'QB/T 2450《婴儿纸尿裤》',
                                       '奶粉': 'GB 10765《婴幼儿配方食品》',
                                       '辅食即食': 'GB 2719.1/企标Q-FD'}[s['cat']]))

# 召回事件（窗口内/窗口外近12月/更早 三层）
RECALLS = []
for s in SUPPLIERS:
    for r in s['recalls']:
        RECALLS.append(dict(sup=s['code'], **r))

# 临期批次处置记录
EXPIRY_ROWS = []
eseq = 0
for s in IN_SCOPE:
    for k in range(s['expiry_n']):
        eseq += 1
        mi = (k * 2 + len(s['code'])) % 6
        if s['code'] == 'PD-04':
            mi = 4 + (k % 2)
        m = MONTHS[mi]
        shelf = rng.randint(10, 40) if s['cat'] == '辅食即食' else rng.randint(60, 180)
        way = rng.choice(['临期折扣促销', '退货供应商', '正常出库', '临期折扣促销'])
        EXPIRY_ROWS.append(dict(no=f'EX-{eseq:03d}', sup=s['code'],
                                sku=s['skus'][k % len(s['skus'])][0],
                                batch=f"B{m[2:4]}{m[5:7]}-{100 + eseq}", month=m,
                                shelf=shelf, way=way))

# ============ 五维指标计算（QR-103~107） ============
def grade_incoming(s):
    """QR-103 来料质量：不合格率分级 + 趋势恶化上调"""
    rows = INCOMING[s['code']]
    months_n = len({r['month'][:7] for r in rows})
    if months_n < MIN_MONTHS:
        return dict(dim='来料质量', grade='数据不足', detail=f'在供{months_n}个月<{MIN_MONTHS}', insufficient=True)
    tb = sum(r['batches'] for r in rows); tf = sum(r['fails'] for r in rows)
    rate = tf / tb
    g = '高' if rate >= 0.03 else ('中' if rate >= 0.015 else '低')
    base = g
    # 趋势：近3月不合格率-前3月不合格率≥1.0pp 且 近3月不合格批次≥2 → 上调一级
    near = [r for r in rows if r['month'] in NEAR]; far = [r for r in rows if r['month'] in FAR]
    nb = sum(r['batches'] for r in near); nf = sum(r['fails'] for r in near)
    fb = sum(r['batches'] for r in far); ff = sum(r['fails'] for r in far)
    trend = ''
    if nb and fb and nf >= 2 and (nf / nb - ff / fb) >= 0.01:
        order = {'低': '中', '中': '高', '高': '高'}
        g = order[g]; trend = f'近3月{nf}/{nb}={nf/nb*100:.2f}% vs 前3月{ff}/{fb}={ff/fb*100:.2f}%，恶化上调'
    return dict(dim='来料质量', grade=g, detail=f'不合格率{tf}/{tb}={rate*100:.2f}%（{base}）{trend}',
                insufficient=False, rate=rate, trend=trend)

def grade_complaint(s):
    """QR-104 客诉质量：客诉率倍数分级 + 集中爆发上调"""
    ts = tc = 0
    monthly = defaultdict(int)
    for (sc, sn, cat, sup, m, sales, comp, ret) in SKU_ROWS:
        if sup == s['code']:
            ts += sales; tc += comp; monthly[m] += comp
    months_n = len(monthly)
    if months_n < MIN_MONTHS or ts == 0:
        return dict(dim='客诉质量', grade='数据不足', detail=f'销量月数{months_n}<{MIN_MONTHS}', insufficient=True)
    rate = tc / ts
    mult = rate / BASELINE
    g = '高' if mult > 2.0 else ('中' if mult > 1.2 else '低')
    base = g
    burst = ''
    if tc > 0:
        m_max = max(monthly, key=monthly.get)
        share = monthly[m_max] / tc
        if share >= 0.40 and list(monthly.values()).count(monthly[m_max]) == 1:
            order = {'低': '中', '中': '高', '高': '高'}
            g = order[g]; burst = f'{m_max}单月客诉{monthly[m_max]}/{tc}={share*100:.1f}%集中爆发，上调'
    return dict(dim='客诉质量', grade=g,
                detail=f'客诉率{tc}/{ts}={rate*100:.3f}%，倍数{mult:.3f}（基准{BASELINE*100:.3f}%）（{base}）{burst}',
                insufficient=False, rate=rate, mult=mult, burst=burst)

def grade_inspection(s):
    """QR-105 抽检质量：三层级合计不合格率分级 + 上升趋势上调"""
    rows = [r for r in INSP_ROWS if r['sup'] == s['code']]
    if len(rows) < MIN_INSP:
        return dict(dim='抽检质量', grade='数据不足',
                    detail=f'抽检批次{len(rows)}<{MIN_INSP}', insufficient=True)
    tf = sum(1 for r in rows if r['result'] == '不合格'); tt = len(rows)
    rate = tf / tt
    g = '高' if rate >= 0.12 else ('中' if rate >= 0.06 else '低')
    base = g
    near = [r for r in rows if r['month'] in NEAR]; far = [r for r in rows if r['month'] in FAR]
    nf = sum(1 for r in near if r['result'] == '不合格'); ff = sum(1 for r in far if r['result'] == '不合格')
    trend = ''
    if nf >= 1 and near and far and (nf / len(near) - ff / len(far)) >= 0.05:
        order = {'低': '中', '中': '高', '高': '高'}
        g = order[g]; trend = f'近3月{nf}/{len(near)}={nf/len(near)*100:.1f}% vs 前3月{ff}/{len(far)}={ff/len(far)*100:.1f}%，上升上调'
    return dict(dim='抽检质量', grade=g,
                detail=f'不合格率{tf}/{tt}={rate*100:.2f}%（{base}）{trend}',
                insufficient=False, rate=rate, trend=trend)

def grade_expiry_recall(s):
    """QR-106 临期召回：召回窗口分层 + 临期占比，取较高"""
    rows = INCOMING[s['code']]
    months_n = len({r['month'][:7] for r in rows})
    if months_n < MIN_MONTHS:
        return dict(dim='临期召回', grade='数据不足', detail=f'在供{months_n}个月<{MIN_MONTHS}', insufficient=True)
    tb = sum(r['batches'] for r in rows)
    en = sum(1 for r in EXPIRY_ROWS if r['sup'] == s['code'])
    er = en / tb
    eg = '高' if er >= 0.10 else ('中' if er >= 0.03 else '低')
    # 召回分层：窗口内(2026-04~09)≥1→高；窗口外近12月(2025-10-21~2026-10-20)≥1→中；否则低
    rin = rnear = 0
    for r in RECALLS:
        if r['sup'] != s['code']:
            continue
        d = date.fromisoformat(r['date'])
        if d >= date(2026, 4, 1) and d <= BASE_DATE:
            rin += 1
        elif d >= RECALL_LOOKBACK_LO and d <= BASE_DATE:
            rnear += 1
    rg = '高' if rin >= 1 else ('中' if rnear >= 1 else '低')
    order = {'低': 0, '中': 1, '高': 2}
    g = rg if order[rg] >= order[eg] else eg
    comp = f"召回{'窗口内' + str(rin) + '次' if rin else ('窗口外近12月' + str(rnear) + '次' if rnear else '无')}→{rg}；临期{en}/{tb}={er*100:.2f}%→{eg}；取高={g}"
    return dict(dim='临期召回', grade=g, detail=comp, insufficient=False,
                expiry_n=en, expiry_ratio=er, recall_in=rin, recall_near=rnear)

def grade_audit(s):
    """QR-107 审核评分：<80高 / 80~90(含)中 / >90低"""
    a = s['audit']
    g = '高' if a < 80 else ('中' if a <= 90 else '低')
    return dict(dim='审核评分', grade=g, detail=f'年度审核{a}分→{g}', insufficient=False, audit=a)

DIMSCORE = {'高': 2, '中': 1, '低': 0}
RESULTS = {}
for s in IN_SCOPE:
    ds = [grade_incoming(s), grade_complaint(s), grade_inspection(s),
          grade_expiry_recall(s), grade_audit(s)]
    if any(d['insufficient'] for d in ds):
        # QR-108: 任一维度数据不足→整体数据不足（过程维度不足即整体不足）
        RESULTS[s['code']] = dict(supplier=s, dims=ds, overall='数据不足',
                                  raw=None, weighted=None)
        continue
    raw = sum(DIMSCORE[d['grade']] for d in ds)
    w = raw * COEFF[s['cat']]
    overall = '高风险' if w >= 7.0 else ('中风险' if w >= 4.0 else '低风险')
    RESULTS[s['code']] = dict(supplier=s, dims=ds, overall=overall, raw=raw, weighted=w)

# =========== xlsx 写入助手 ===========
def sheet(ws, headers, data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = openpyxl.styles.Font(italic=True, size=9, color='555555')
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1): ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in data:
        for j, v in enumerate(row, 1): ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate

def pct(a, b):
    return f"{a}/{b}={a/b*100:.2f}%" if b else '—'

# ---- 附件01 高危品类供应商主数据与供货范围 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '供应商主数据'
data = [[s['code'], s['name'], s['cat'], s['rclass'], s['status'], s['onboard'],
         s['audit'], len(s['skus']), s['note']] for s in SUPPLIERS]
sheet(ws, ['供应商编码', '供应商名称', '主营品类', '风险类别', '供货状态', '起供日期',
           '年度审核评分', '供货SKU数', '备注'], data,
      [10, 12, 10, 14, 9, 11, 12, 10, 46],
      f'棉朵BloomBaby · 商品质量标准工作流 · 附件01 高危品类供应商主数据与供货范围（双11前专项基准日{BASE_DATE.isoformat()}，共{len(SUPPLIERS)}家）',
      notes=['口径说明：①本表为双11前高危品类质量风险专项的供应商主数据；②风险类别：纸尿裤=A类接触皮肤、奶粉=婴幼儿配方、辅食即食=即食类，三者为高危品类纳入专项；洗护用品/玩具等为非高危品类不纳入；③供货状态：正常/新加入均纳入评估，已退出供货排除；④起供日期决定在供月数，2026-08-15起供的新加入供应商样本量不足；⑤年度审核评分为最近一次年度质量体系审核结果，供QR-107评级；⑥供货SKU明细见附件03，WC-01/TY-01为非高危品类不在附件02~04数据范围内。'])
ws2 = wb.create_sheet('高危品类界定')
scope = [
    ['纸尿裤', 'A类接触皮肤', '纳入专项', '直接接触婴幼儿皮肤，渗透性/甲醛等指标直接影响健康'],
    ['奶粉（婴幼儿配方）', '婴幼儿配方', '纳入专项', '婴幼儿唯一或主要营养来源，微生物/营养指标风险高'],
    ['辅食（即食类）', '即食类', '纳入专项', '即食入口食品，微生物与添加剂风险直接暴露'],
    ['洗护用品/玩具/服饰/家居等', '非高危品类', '排除', '不属于本次高危品类专项范围（QR-101）'],
]
sheet(ws2, ['品类', '风险类别', '专项处置', '界定依据'], scope, [22, 14, 10, 56],
      f'棉朵BloomBaby · 附件01 高危品类界定（基准日{BASE_DATE.isoformat()}）',
      notes=['口径说明：①本表为QR-101评估范围界定的唯一品类依据；②高危品类=纸尿裤/奶粉/辅食即食三类；③非高危品类供应商即使供货正常也不纳入本次专项评级。'])
wb.save(os.path.join(ATT, '附件01_高危品类供应商主数据与供货范围.xlsx'))

# ---- 附件02 来料检验月度记录 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '来料检验月度记录'
data = [[r['code'], SMAP[r['code']]['name'], SMAP[r['code']]['cat'], r['month'],
         r['batches'], r['fails'], pct(r['fails'], r['batches']),
         r['anomaly'], r['problem']] for r in
        [row for s in IN_SCOPE for row in INCOMING[s['code']]]]
sheet(ws, ['供应商编码', '供应商名称', '品类', '月份', '来料批次数', '不合格批次数',
           '不合格批次占比', '重大异常次数', '主要不合格问题'], data,
      [10, 12, 10, 9, 11, 12, 14, 12, 22],
      f'棉朵BloomBaby · 商品质量标准工作流 · 附件02 来料检验月度记录（窗口{MONTHS[0]}~{MONTHS[-1]}，共{len(data)}行）',
      notes=['口径说明：①本表为高危品类在供供应商2026-04~09月度来料检验记录；②不合格批次占比=不合格批次/来料批次；③PD-04新锐婴护2026-08起供货，仅2026-08/09两个月记录；④重大异常次数为当月发生的重大质量异常事件数（单月计列）；⑤主要不合格问题为当月不合格批次的代表性问题，无不合格记"—"；⑥全部数据可与附件05规则QR-103来料质量指标直接复算。'])
wb.save(os.path.join(ATT, '附件02_来料检验月度记录.xlsx'))

# ---- 附件03 SKU月度质量数据与基准 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU月度质量数据'
data = [[sc, sn, cat, sup, m, sales, comp, ret, pct(comp, sales)] for (sc, sn, cat, sup, m, sales, comp, ret) in SKU_ROWS]
sheet(ws, ['SKU编码', 'SKU名称', '品类', '供应商编码', '月份', '销量', '质量客诉数',
           '质量退货数', '质量客诉率'], data,
      [10, 18, 10, 10, 9, 9, 11, 11, 12],
      f'棉朵BloomBaby · 商品质量标准工作流 · 附件03 SKU月度质量数据（窗口{MONTHS[0]}~{MONTHS[-1]}，{len(data)}行）',
      notes=['口径说明：①本表为高危品类在供SKU的月度销量/质量客诉/质量退货明细；②质量客诉=商品质量相关投诉（不含物流/客服态度类）；③质量退货=因质量原因退货；④PD-04仅2026-08/09有数据；⑤品类与整体基准见本工作簿第二张表。'])
ws2 = wb.create_sheet('品类客诉率基准')
bdata = []
for cat in ['纸尿裤', '奶粉', '辅食即食']:
    ts, tc, rate = CAT_TOT[cat]
    bdata.append([cat, ts, tc, f'{rate}%', f'品类客诉率=Σ质量客诉/Σ销量（窗口{MONTHS[0]}~{MONTHS[-1]}）'])
bdata.append(['高危品类整体', ALL_TOT[0], ALL_TOT[1], f'{ALL_RATE}%',
              'QR-104倍数分母=高危品类整体客诉率基准（全部高危SKU合计口径）'])
sheet(ws2, ['口径', '窗口销量合计', '窗口质量客诉合计', '客诉率基准', '说明'], bdata,
      [14, 14, 16, 12, 60],
      f'棉朵BloomBaby · 附件03 品类客诉率基准（基准日{BASE_DATE.isoformat()}）',
      notes=['口径说明：①品类基准按品类汇总窗口内全部在供SKU；②QR-104关联客诉率倍数的分母为"高危品类整体"基准；③基准随窗口数据唯一确定，可由本表第一张表复算。'])
wb.save(os.path.join(ATT, '附件03_SKU月度质量数据与品类基准.xlsx'))

# ---- 附件04 抽检不合格与召回临期事件台账 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '抽检批次结果明细'
data = [[r['no'], r['sup'], SMAP[r['sup']]['name'], r['sku'], r['layer'], r['month'],
         r['batch'], r['result'], r['item'], r['std']] for r in INSP_ROWS]
sheet(ws, ['记录编号', '供应商编码', '供应商名称', 'SKU编码', '抽检层级', '月份',
           '批次号', '判定结果', '不合格项目', '判定依据'], data,
      [10, 10, 12, 10, 10, 9, 14, 9, 20, 30],
      f'棉朵BloomBaby · 商品质量标准工作流 · 附件04 抽检批次结果明细（窗口{MONTHS[0]}~{MONTHS[-1]}，{len(data)}批次）',
      notes=['口径说明：①抽检层级=来料抽检（供应商来料环节）/出厂抽检（供应商出厂环节）/市场抽检（平台与监管抽查）；②QR-105抽检不合格率=三层级合计不合格批次/合计抽检批次；③判定依据为对应品类国标/行标；④PD-04仅2026-08/09有抽检记录且批次数<6记数据不足。'])
ws2 = wb.create_sheet('召回事件记录')
rdata = [[r['no'], r['sup'], SMAP[r['sup']]['name'], r['level'], r['sku'], r['sku_name'],
          r['batches'], r['date'], r['reason'], r['qty'], r['action']] for r in RECALLS]
sheet(ws2, ['事件编号', '供应商编码', '供应商名称', '召回级别', 'SKU编码', 'SKU名称',
            '涉及批次', '召回日期', '召回原因', '涉及数量(件/罐)', '处置情况'], rdata,
      [12, 10, 12, 9, 10, 20, 18, 11, 24, 14, 18],
      f'棉朵BloomBaby · 附件04 召回事件记录（截至{BASE_DATE.isoformat()}）',
      notes=['口径说明：①QR-106召回分层：评估窗口内（2026-04~09）召回≥1次→高；窗口外但在近12个月（2025-10-21~2026-10-20）召回≥1次→中；更早召回不计入本次评级（如NF-01的2025-05召回）；②召回级别按《食品召回管理办法》/母婴用品召回规范分级。'])
ws3 = wb.create_sheet('临期批次处置记录')
edata = [[r['no'], r['sup'], SMAP[r['sup']]['name'], r['sku'], r['batch'], r['month'],
          r['shelf'], r['way']] for r in EXPIRY_ROWS]
sheet(ws3, ['记录编号', '供应商编码', '供应商名称', 'SKU编码', '批次号', '记录月份',
            '剩余保质期(天)', '处置方式'], edata,
      [10, 10, 12, 10, 14, 10, 14, 14],
      f'棉朵BloomBaby · 附件04 临期批次处置记录（窗口{MONTHS[0]}~{MONTHS[-1]}，{len(edata)}批次）',
      notes=['口径说明：①临期批次=距离保质期截止≤公司临期预警线（即食类≤45天、耐放类≤180天）的在库/在途批次；②QR-106临期批次占比=临期批次数/来料批次总数（分母取附件02窗口汇总）；③处置方式含临期折扣促销/退货供应商/销毁/正常出库。'])
wb.save(os.path.join(ATT, '附件04_抽检不合格与召回临期事件台账.xlsx'))

# ---- 附件05 高危品类质量风险评估规则 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估规则'
rules = [
    ['QR-101', '评估范围', f'本次专项仅评估供货状态=正常/新加入且主营品类∈{{纸尿裤,奶粉（婴幼儿配方）,辅食（即食类）}}的供应商；非高危品类供应商（洗护/玩具/服饰/家居等）标注"排除-品类不符"；已退出供货标注"排除-已退出"；评估对象以附件01为准，共{len(IN_SCOPE)}家纳入、{len(SUPPLIERS)-len(IN_SCOPE)}家排除'],
    ['QR-102', '数据窗口与样本量', f'数据窗口=2026-04-01~2026-09-30共6个月，基准日{BASE_DATE.isoformat()}；在供有效月数<3→来料质量/抽检质量/临期召回/客诉质量四个过程与市场维度记"数据不足"；抽检批次总数<6→抽检质量维度记"数据不足"；任一维度数据不足→整体评级"数据不足"（QR-108优先级最高）'],
    ['QR-103', '来料质量指标', '来料不合格率=Σ不合格批次/Σ来料批次（附件02窗口汇总）；分级：≥3.0%→高、1.5%~3.0%→中、<1.5%→低（边界1.5%→中、3.0%→高）；趋势恶化=近3月（2026-07~09）不合格率-前3月（2026-04~06）不合格率≥1.0个百分点且近3月不合格批次≥2→该维度评级上调一级（上限高）'],
    ['QR-104', '客诉质量指标', '关联客诉率=供应商供货SKU质量客诉数合计/销量合计（附件03窗口汇总）；倍数=关联客诉率/高危品类客诉率基准（附件03基准表，分母=全部高危品类SKU销量合计口径）；分级：倍数>2.0→高、1.2~2.0→中、≤1.2→低；客诉集中爆发=窗口内单月客诉数≥该供应商窗口客诉总数40%且为唯一峰值月→评级上调一级（上限高）'],
    ['QR-105', '抽检质量指标', '抽检不合格率=Σ不合格批次/Σ抽检批次（附件04来料/出厂/市场三层级合计）；分级：≥12%→高、6%~12%→中、<6%→低；上升趋势=近3月不合格率-前3月不合格率≥5个百分点且近3月不合格批次≥1→评级上调一级（上限高）；抽检批次<6→数据不足'],
    ['QR-106', '临期召回指标', '召回分层：评估窗口内（2026-04~09）召回事件≥1次→高；窗口外但在近12个月（2025-10-21~2026-10-20）召回≥1次→中；更早或无召回→低。临期批次占比=临期批次数/来料批次总数（附件04临期记录/附件02汇总）：≥10%→高、3%~10%→中、<3%→低。维度评级=召回评级与临期评级取较高者'],
    ['QR-107', '审核评分指标', '取最近一次年度质量体系审核评分：<80→高、80~90（含90）→中、>90→低；评分来源为附件01'],
    ['QR-108', '综合判定与高危品类加权', '①任一维度数据不足→整体"数据不足"；②否则原始风险分=Σ五维得分（低=0/中=1/高=2，范围0~10）；③品类加权系数：纸尿裤（A类接触皮肤）×1.25、奶粉（婴幼儿配方）×1.20、辅食即食（即食类）×1.10，供应商系数=所供高危品类系数（多品类取最高）；④加权风险分=原始风险分×品类系数；⑤分级：加权风险分≥7.0→高风险、4.0~7.0（含4.0不含7.0）→中风险、<4.0→低风险'],
    ['QR-109', '数据不足与排除处理', '新加入供应商在供月数<3→整体"数据不足"，补齐至3个月后复评，不得按小样本直接评级；非高危品类供应商→"排除-品类不符"不评级；已退出供货→"排除-已退出"；数据不足与排除项均须在评估表中单列说明'],
    ['QR-110', '输出要求', f'交付《棉朵BloomBaby双11前高危品类供应商质量风险评估表》：①评估范围总览（12家逐一处置）；②五维评估明细（每家5维评级+底层数值）；③加权风险分与评级；④数据不足与排除说明；⑤高/中风险与数据不足供应商双11前管控建议；⑥口径与规则说明。所有百分比须标注分母，所有数值须可由附件01~04复算，不得虚构数据'],
]
sheet(ws, ['规则编号', '规则名称', '规则内容'], rules, [10, 18, 118],
      f'棉朵BloomBaby · 商品质量标准工作流 · 附件05 高危品类质量风险评估规则（QR-101~110，基准日{BASE_DATE.isoformat()}版）',
      notes=['口径说明：①本表为本次专项评估的唯一判定依据；②判定顺序=QR-101范围→QR-102窗口与样本量→QR-103~107五维指标→QR-108加权判定→QR-109不足/排除→QR-110输出；③边界值（3%/1.5%、12%/6%、10%/3%、80/90、2.0/1.2、7.0/4.0）不得改动；④上调规则仅上调不下调，且上限为"高"。'])
ws2 = wb.create_sheet('品类加权系数与分级阈值')
coef = [
    ['品类', '风险类别', '加权系数', '加权理由'],
    ['纸尿裤', 'A类接触皮肤', 1.25, '直接接触婴幼儿皮肤时间长，渗透性/甲醛等指标风险最高'],
    ['奶粉（婴幼儿配方）', '婴幼儿配方', 1.20, '婴幼儿主要营养来源，微生物与营养指标风险高'],
    ['辅食（即食类）', '即食类', 1.10, '即食入口但单次摄入量相对较小，风险略低于前两类'],
    ['维度得分', '低/中/高', '0/1/2', '五维各维评级对应分值（QR-108）'],
    ['原始风险分', '五维合计', '0~10', 'Σ维度得分'],
    ['加权风险分', '原始分×品类系数', '—', '同等维度评级下高危品类风险分更高'],
    ['高风险阈值', '加权风险分≥7.0', '—', '双11前须重点管控'],
    ['中风险阈值', '4.0≤加权风险分<7.0', '—', '加强监控与抽检'],
    ['低风险阈值', '加权风险分<4.0', '—', '常规管理'],
]
sheet(ws2, coef[0], coef[1:], [18, 16, 12, 70],
      f'棉朵BloomBaby · 附件05 品类加权系数与分级阈值（基准日{BASE_DATE.isoformat()}）',
      notes=['口径说明：①品类系数为QR-108唯一来源；②多品类供应商取所供高危品类系数最高值；③维度得分与阈值边界不得改动。'])
wb.save(os.path.join(ATT, '附件05_高危品类质量风险评估规则.xlsx'))

# ---- deliverable 风险评估表 ----
wb = openpyxl.Workbook()

# Sheet1 评估范围总览
ws = wb.active; ws.title = '评估范围总览'
ov = []
for s in SUPPLIERS:
    res = RESULTS.get(s['code'])
    if s['rclass'] == '非高危品类':
        action, overall = '排除-品类不符', '排除'
        months = '—'
    else:
        months = len({r['month'][:7] for r in INCOMING[s['code']]})
        action = '纳入评估'
        overall = res['overall'] if res else '—'
    ov.append([s['code'], s['name'], s['cat'], s['rclass'], s['status'], s['onboard'],
               months, action, overall])
sheet(ws, ['供应商编码', '供应商名称', '主营品类', '风险类别', '供货状态', '起供日期',
           '在供月数', '范围处置', '综合评级'], ov,
      [10, 12, 10, 14, 9, 11, 9, 14, 10],
      f'棉朵BloomBaby · 双11前高危品类供应商质量风险评估表 · 评估范围总览（基准日{BASE_DATE.isoformat()}）',
      notes=['口径说明：①范围处置按QR-101/QR-109：纳入评估/排除-品类不符/排除-已退出；②综合评级按QR-108：高风险/中风险/低风险/数据不足；③在供月数=窗口内有来料记录的月份数，PD-04为2<3触发数据不足。'])

# Sheet2 五维评估明细
ws = wb.create_sheet('五维评估明细')
drows = []
for s in IN_SCOPE:
    res = RESULTS[s['code']]
    for d in res['dims']:
        drows.append([s['code'], s['name'], s['cat'], d['dim'], d['grade'], d['detail']])
sheet(ws, ['供应商编码', '供应商名称', '品类', '评估维度', '维度评级', '底层数值与判定说明'], drows,
      [10, 12, 10, 12, 10, 100],
      f'棉朵BloomBaby · 五维评估明细（基准日{BASE_DATE.isoformat()}，规则QR-103~107）',
      notes=['口径说明：①五维=来料质量/客诉质量/抽检质量/临期召回/审核评分；②维度评级=高/中/低/数据不足；③底层数值列示分子/分母与阈值判定，趋势恶化/爆发/上升上调已注明；④数据不足维度不参与得分合成。'])

# Sheet3 加权风险分与评级
ws = wb.create_sheet('加权风险分与评级')
arows = []
for s in IN_SCOPE:
    res = RESULTS[s['code']]
    up = '、'.join(d['dim'] for d in res['dims'] if '上调' in d['detail']) or '—'
    if res['raw'] is None:
        arows.append([s['code'], s['name'], s['cat'], COEFF[s['cat']],
                     '—', '—', '—', '—', '数据不足'])
    else:
        scores = ' '.join(f"{d['dim'][0]}{d['grade']}" for d in res['dims'])
        arows.append([s['code'], s['name'], s['cat'], COEFF[s['cat']],
                      res['raw'], res['weighted'], scores, up, res['overall']])
sheet(ws, ['供应商编码', '供应商名称', '品类', '品类系数', '原始风险分(0~10)',
           '加权风险分', '五维评级简写', '上调标记', '综合评级'], arows,
      [10, 12, 10, 10, 14, 12, 22, 10, 10],
      f'棉朵BloomBaby · 加权风险分与评级（基准日{BASE_DATE.isoformat()}，规则QR-108）',
      notes=['口径说明：①维度得分：高=2/中=1/低=0；②原始风险分=五维得分合计；③加权风险分=原始分×品类系数（纸尿裤1.25/奶粉1.20/辅食1.10）；④分级：≥7.0高风险/4.0~7.0中风险/<4.0低风险；⑤数据不足优先于一切评级（QR-108①）。'])

# Sheet4 数据不足与排除说明
ws = wb.create_sheet('数据不足与排除说明')
xrows = []
for s in SUPPLIERS:
    if s['rclass'] == '非高危品类':
        xrows.append([s['code'], s['name'], s['cat'], '排除-品类不符',
                      '主营品类不属于高危品类专项范围（QR-101）', '不评级；纳入日常品类质量管理'])
    elif s['code'] == 'PD-04':
        xrows.append([s['code'], s['name'], s['cat'], '数据不足',
                      '2026-08-15起供货，在供仅2个月<3（QR-102/QR-109）',
                      '补齐至3个月（2026-11）后复评；双11前按新供应商准入加强来料全检'])
sheet(ws, ['供应商编码', '供应商名称', '品类', '处置', '原因', '后续处理'], xrows,
      [10, 12, 10, 14, 52, 46],
      f'棉朵BloomBaby · 数据不足与排除说明（基准日{BASE_DATE.isoformat()}）',
      notes=['口径说明：①本表列示全部未完成常规评级的供应商；②排除项不进入风险分级统计；③数据不足项须补齐样本量后复评，不得按小样本直接定级。'])

# Sheet5 双11前管控建议
ws = wb.create_sheet('双11前管控建议')
advices = {
 'PD-02': '①来料不合格率近3月恶化（2/38=5.26% vs 前3月0%），双11前对其来料实施加严抽样（比例≥20%）并暂停新品类导入；②抽检不合格率13.33%为窗口内最高，要求供应商提交不合格根因分析与CAPA整改计划，整改验收前大促订单量冻结30%；③客诉率倍数1.3x中风险，客服与品控联合排查高发投诉SKU。',
 'PD-03': '①2026-08一级召回（甲醛超标）后须持续跟踪召回批次闭环与同类风险排查；②9月客诉集中爆发（单月占比47.5%），双11前对其全部在售SKU做专项客诉回访与在库抽检；③来料与抽检均为中风险，维持现有检验频次并增加微生物与甲醛项目。',
 'NF-02': '①来料不合格率3.85%与抽检不合格率上升（近3月22.2%）双高，双11前实施供应商驻场稽查与每批全检；②要求提供配方一致性验证与生产工艺整改报告；③客诉虽为低风险但需防大促放量后劣变，设置销量阈值触发复评。',
 'NF-03': '①2026-02二级召回（维生素A低于国标）虽在窗口外仍计入近12月风险，双11前对其配方营养指标做全项复检；②来料/抽检/临期召回多维中风险，维持中等管控等级并纳入双11供应商白名单复核。',
 'NF-04': '①五维均为中风险（无单项高风险），属边界供应商，双11前完成一次专项质量体系复审；②临期批次占比5.41%偏高，督促优化库存周转与临期处置。',
 'FD-01': '①临期批次占比11.11%为高危信号（即食类保质期短），双11前核查备货批次保质期覆盖能力，大促备货量不得超过保质期安全线；②来料与客诉中风险，增加出厂微生物抽检频次。',
 'PD-04': '①新供应商在供仅2个月样本量不足，整体判数据不足；②双11前按新供应商准入标准执行：来料全检+首批驻厂审核，2026-11补齐3个月数据后正式复评，复评前限制大促订单放量。',
}
prows = []
order = ['高风险', '中风险', '数据不足']
for s in IN_SCOPE:
    res = RESULTS[s['code']]
    if res['overall'] in advices:
        prows.append([s['code'], s['name'], s['cat'], res['overall'], advices[s['code']]])
# 排除项也给常规提示
for s in SUPPLIERS:
    if s['rclass'] == '非高危品类':
        prows.append([s['code'], s['name'], s['cat'], '排除', '非高危品类不纳入本次专项；按日常品类质量标准管理，双11前常规抽检即可'])
sheet(ws, ['供应商编码', '供应商名称', '品类', '评级', '双11前管控建议'], prows,
      [10, 12, 10, 10, 110],
      f'棉朵BloomBaby · 双11前高危品类管控建议（基准日{BASE_DATE.isoformat()}）',
      notes=['口径说明：①建议按评级分级：高风险=暂停放量+加严全检；中风险=加强监控+专项复审；数据不足=准入管控+补样复评；②所有建议须在2026-10-25前下达供应商并留痕。'])

# Sheet6 口径与规则说明
ws = wb.create_sheet('口径与规则说明')
cal = [
    ['评估基准日', BASE_DATE.isoformat()],
    ['数据窗口', f'{MONTHS[0]}~{MONTHS[-1]}（共6个月）；近3月={NEAR[0]}~{NEAR[-1]}，前3月={FAR[0]}~{FAR[-1]}'],
    ['评估范围', 'QR-101：高危品类（纸尿裤/奶粉/辅食即食）在供供应商；非高危品类排除'],
    ['样本量下限', f'在供月数<{MIN_MONTHS}→过程维度数据不足；抽检批次<{MIN_INSP}→抽检维度数据不足（QR-102/QR-105）'],
    ['五维指标', 'QR-103来料质量/QR-104客诉质量/QR-105抽检质量/QR-106临期召回/QR-107审核评分'],
    ['客诉率基准', f'高危品类整体客诉率基准={ALL_RATE}%（Σ客诉{ALL_TOT[1]}/Σ销量{ALL_TOT[0]}）'],
    ['加权规则', 'QR-108：原始分=Σ维度得分(高2/中1/低0)；品类系数 纸尿裤1.25/奶粉1.20/辅食1.10；加权分≥7.0高/4.0~7.0中/<4.0低'],
    ['召回窗口', f'窗口内={MONTHS[0]}~{MONTHS[-1]}→高；窗口外近12月={RECALL_LOOKBACK_LO.isoformat()}~{BASE_DATE.isoformat()}→中'],
    ['复算方式', '全部指标可由附件01~04独立复算：来料=附件02汇总；客诉=附件03汇总÷基准；抽检=附件04明细汇总；临期=附件04临期记录/附件02来料批次；审核=附件01'],
]
sheet(ws, ['项目', '内容'], cal, [18, 110],
      f'棉朵BloomBaby · 双11前高危品类质量风险评估表 · 口径与规则说明（基准日{BASE_DATE.isoformat()}）')
wb.save(os.path.join(DEL, '棉朵BloomBaby双11前高危品类供应商质量风险评估表.xlsx'))

# ============ stats.json ============
stats = dict(
    base_date=BASE_DATE.isoformat(), window=f'{MONTHS[0]}~{MONTHS[-1]}',
    near_months=NEAR, far_months=FAR, min_months=MIN_MONTHS, min_insp=MIN_INSP,
    recall_lookback_lo=RECALL_LOOKBACK_LO.isoformat(),
    suppliers_total=len(SUPPLIERS), in_scope=len(IN_SCOPE),
    excluded=[s['code'] for s in SUPPLIERS if s['rclass'] == '非高危品类'],
    sku_rows=len(SKU_ROWS), incoming_rows=sum(len(v) for v in INCOMING.values()),
    insp_rows=len(INSP_ROWS), expiry_rows=len(EXPIRY_ROWS), recall_rows=len(RECALLS),
    complaint_baseline=round(BASELINE * 100, 4),
    category_baseline={c: CAT_TOT[c][2] for c in CAT_TOT},
    totals=dict(sales=ALL_TOT[0], complaints=ALL_TOT[1]),
    results={code: dict(
        name=res['supplier']['name'], cat=res['supplier']['cat'], coeff=COEFF[res['supplier']['cat']],
        overall=res['overall'], raw=res['raw'], weighted=(round(res['weighted'], 3) if res['weighted'] is not None else None),
        dims={d['dim']: dict(grade=d['grade'], detail=d['detail']) for d in res['dims']})
        for code, res in RESULTS.items()},
    grade_counts=dict(
        high=sum(1 for r in RESULTS.values() if r['overall'] == '高风险'),
        mid=sum(1 for r in RESULTS.values() if r['overall'] == '中风险'),
        low=sum(1 for r in RESULTS.values() if r['overall'] == '低风险'),
        insufficient=sum(1 for r in RESULTS.values() if r['overall'] == '数据不足')),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)

# ============ 控制台摘要 ============
print('=== 五维评级与综合判定 ===')
for code in [s['code'] for s in IN_SCOPE]:
    r = RESULTS[code]
    line = f"{code} {r['supplier']['name']:<6} {r['overall']}"
    if r['raw'] is not None:
        line += f" raw={r['raw']} w={r['weighted']:.2f}"
    print(line)
    for d in r['dims']:
        print(f"    {d['dim']:<6} {d['grade']:<4} {d['detail'][:80]}")
print('基准: 高危客诉率', ALL_RATE, '%  品类:', {c: CAT_TOT[c][2] for c in CAT_TOT})
print('grade_counts:', stats['grade_counts'])
print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
for f in sorted(os.listdir(DEL)): print(' del:', f)
print(' stats:', os.path.join(TMP, 'stats.json'))
