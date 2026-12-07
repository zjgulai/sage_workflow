#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7709037498102845220 · 推荐搜索算法运营工作流/监控推荐模型漂移（wave07-T2）
场景：棉朵母婴跨境平台 BloomBaby，排序模型 rank_model_v2025.12.12 于 2025-12-12 双12
全量上线后运行稳定（监控期内无模型版本变更）。2026-01-10 年货节大促开启，平台同步
上线「新人专享礼包」拉新投放（TikTok/信息流买量），新客曝光占比由约 8.5% 骤升至约
24%，特征分布（输入侧）发生显著偏移；全站CTR触发告警，需执行新老客分群归因
（辛普森悖论核查），判定漂移成因并输出《推荐模型年货节冷启动漂移监控报告》。

与姊妹题 T1（7709037461355188009 双11模型上线漂移：PSI/CSI/KL+特征×CTR双视角、
类目曝光再分配归因）差异：
- 漂移成因=拉新 campaign 致人群结构变化（先验漂移/prior shift），非模型版本变更；
- 核心判定=DR-05 分群归因规则：全站CTR/RPM下降但新老客分群内指标均在±5%内，
  判「人群混合效应（辛普森悖论）」，降级为结构性观察并转冷启动策略工单；
- 新增 DR-02 人群结构绝对变化规则、DR-09 新客冷启动专项规则；
- 事件=CART凑单模块配置错误（01-12 20:00-22:00 曝光-45%）+ 纸尿裤品类日（01-13）。

数据窗口：2025-12-26~2026-01-13（19天）；对比基线=2026-01-06~09（年货节前4天），
漂移期=2026-01-10~13（年货节4天），更早 2025-12-26~2026-01-05 仅趋势参考。

产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本确定性生成并聚合，附件可独立复算。
"""
import json, os, sys, math
from datetime import date, timedelta

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..'))
sys.path.insert(0, os.path.join(ROOT, 'tmp'))
import openpyxl
from xlsxutil import style_sheet

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 常量 ============
SLOTS = {
    'FEED': '首页信息流推荐',
    'SRP':  '搜索结果页推荐',
    'PDP':  '商品详情页推荐',
    'CART': '购物车凑单推荐',
    'DONE': '订单完成页推荐',
}
CATS = ['纸尿裤湿巾', '奶粉辅食', '喂养', '家居寝具', '洗护', '玩具', '服饰', '孕产', '健康监测', '出行装备']
COHORTS = {'老客': '近90天有≥1笔成交的历史用户', '新客': '注册≤7天且无任何历史成交的拉新用户'}

D0 = date(2025, 12, 26); D1 = date(2026, 1, 13)
BASE_DAYS = [date(2026, 1, 6) + timedelta(days=i) for i in range(4)]     # 对比基线 01-06~09
DRIFT_DAYS = [date(2026, 1, 10) + timedelta(days=i) for i in range(4)]   # 漂移期 01-10~13
# 年货节曝光系数（含周末效应叠加）
PROMO = {date(2026, 1, 10): 1.85, date(2026, 1, 11): 2.05, date(2026, 1, 12): 1.95, date(2026, 1, 13): 1.62}
# 新客占比在漂移期内的爬坡系数（01-12 新人券面额上调→冲高）
RAMP = {date(2026, 1, 10): 0.70, date(2026, 1, 11): 0.92, date(2026, 1, 12): 1.08, date(2026, 1, 13): 0.97}

# 流量位基线日曝光（全站四站合计）
SLOT_BASE_IMP = {'FEED': 3_500_000, 'SRP': 2_500_000, 'PDP': 2_000_000, 'CART': 850_000, 'DONE': 1_200_000}
# 新客曝光占比（各流量位）：基线恒定 vs 漂移期末目标；拉新流量主落 FEED/SRP
NS_PRE = {'FEED': .12, 'SRP': .08, 'PDP': .07, 'CART': .05, 'DONE': .04}
NS_POST = {'FEED': .40, 'SRP': .21, 'PDP': .19, 'CART': .16, 'DONE': .14}
# 人群×流量位 CTR（点击PV/曝光PV）：新客=老客×0.50（冷启动，无历史行为特征）
CTR_OLD = {'FEED': .0450, 'SRP': .0980, 'PDP': .0700, 'CART': .1180, 'DONE': .1650}
NEW_CTR_FACTOR = 0.45
# 漂移期内人群内 CTR 相对系数：老客基本持平，新客略降（放量买量致新客质量稀释）
POST_CTR_F = {'老客': 0.990, '新客': 0.990}
# CVR（下单数/点击PV）
CVR_OLD = {'FEED': .0300, 'SRP': .0430, 'PDP': .0360, 'CART': .0700, 'DONE': .0970}
NEW_CVR_FACTOR = 0.60
POST_CVR_F = {'老客': 0.985, '新客': 0.975}
# 加购率（加购数/点击PV）
CART_RATE = {'老客': .145, '新客': .130}
# 客单价（USD，流量位口径）：新客被低价引流款吸引，AOV 更低
AOV_SLOT = {'FEED': 26.0, 'SRP': 52.0, 'PDP': 38.0, 'CART': 30.0, 'DONE': 24.0}
NEW_AOV_FACTOR = 0.75

# 人群×类目曝光权重（各自归一）：新客集中纸尿裤湿巾引流装/洗护/玩具
W_OLD = {'纸尿裤湿巾': .17, '奶粉辅食': .15, '喂养': .12, '家居寝具': .12, '洗护': .10,
         '玩具': .10, '服饰': .08, '孕产': .07, '健康监测': .05, '出行装备': .04}
W_NEW = {'纸尿裤湿巾': .34, '奶粉辅食': .06, '喂养': .14, '家居寝具': .07, '洗护': .13,
         '玩具': .12, '服饰': .09, '孕产': .04, '健康监测': .03, '出行装备': .02}
# 类目CTR修正（人群内）：相对 CTR_OLD×系数
CTR_CAT_MOD = {'纸尿裤湿巾': 1.12, '奶粉辅食': 0.95, '喂养': 1.05, '家居寝具': 0.95, '洗护': 1.08,
               '玩具': 0.92, '服饰': 0.85, '孕产': 0.90, '健康监测': 0.95, '出行装备': 0.90}
NEW_CAT_CTR_FACTOR = 0.50
AOV_CAT = {'纸尿裤湿巾': 28.0, '奶粉辅食': 68.0, '喂养': 24.0, '家居寝具': 42.0, '洗护': 18.0,
           '玩具': 32.0, '服饰': 26.0, '孕产': 35.0, '健康监测': 45.0, '出行装备': 85.0}
# 01-13 年货节品类日-纸尿裤日：纸尿裤湿巾权重×1.55 后按人群内归一（已登记事件）
CAT_DAY = date(2026, 1, 13); CAT_DAY_CAT = '纸尿裤湿巾'; CAT_DAY_BOOST = 1.55
# 01-12 CART 凑单模块配置错误 20:00-22:00：CART 曝光×0.55（已登记事件，DR-07 剔除）
CART_EVT = date(2026, 1, 12); CART_EVT_F = 0.55

def dates():
    out, d = [], D0
    while d <= D1:
        out.append(d); d += timedelta(days=1)
    return out

def weekday_factor(d):
    return 1.10 if d.weekday() >= 5 else 1.00

def day_factor(d):
    return weekday_factor(d) * PROMO.get(d, 1.0)

def _jitter(key, amp=0.015):
    h = 0
    for ch in str(key):
        h = (h * 131 + ord(ch)) % 1000003
    return 1.0 + ((h % 1000) / 1000.0 - 0.5) * 2 * amp

def new_share(slot, d):
    if d in DRIFT_DAYS:
        return NS_PRE[slot] + (NS_POST[slot] - NS_PRE[slot]) * RAMP[d]
    return NS_PRE[slot]

# ============ 日×人群×流量位 明细 ============
def gen_cohort_slot():
    rows = []
    for d in dates():
        f = day_factor(d)
        post = d in DRIFT_DAYS
        for slot in SLOTS:
            tot_imp = SLOT_BASE_IMP[slot] * f
            if d == CART_EVT and slot == 'CART':
                tot_imp *= CART_EVT_F
            tot_imp = int(round(tot_imp * _jitter(f'imp|{d}|{slot}', 0.02)))
            for coh in ('老客', '新客'):
                ns = new_share(slot, d) * _jitter(f'ns|{d}|{slot}', 0.02)
                imp = int(round(tot_imp * (ns if coh == '新客' else 1 - ns)))
                ctr = CTR_OLD[slot] * (NEW_CTR_FACTOR if coh == '新客' else 1.0)
                ctr *= _jitter(f'ctr|{slot}|{coh}', 0.03)
                if post:
                    ctr *= POST_CTR_F[coh]
                clk = int(round(imp * ctr))
                cart = int(round(clk * CART_RATE[coh] * _jitter(f'cart|{d}|{slot}|{coh}', 0.03)))
                cvr = CVR_OLD[slot] * (NEW_CVR_FACTOR if coh == '新客' else 1.0)
                cvr *= _jitter(f'cvr|{slot}|{coh}', 0.03)
                if post:
                    cvr *= POST_CVR_F[coh]
                od = int(round(clk * cvr))
                aov = AOV_SLOT[slot] * (NEW_AOV_FACTOR if coh == '新客' else 1.0)
                gmv = round(od * aov * _jitter(f'aov|{d}|{slot}|{coh}', 0.02), 2)
                rows.append(dict(date=d.isoformat(), cohort=coh, slot=slot, slot_name=SLOTS[slot],
                                 imp=imp, clk=clk, cart=cart, od=od, gmv=gmv))
    return rows

CS_ROWS = gen_cohort_slot()

def _agg(rows, keys):
    out = {}
    for r in rows:
        k = tuple(r[x] for x in keys)
        a = out.setdefault(k, dict(imp=0, clk=0, cart=0, od=0, gmv=0.0))
        for m in ('imp', 'clk', 'cart', 'od'):
            a[m] += r[m]
        a['gmv'] += r['gmv']
    return out

def slot_day_rows():
    agg = _agg(CS_ROWS, ['date', 'slot'])
    return [dict(date=k[0], slot=k[1], slot_name=SLOTS[k[1]], **{m: round(v, 2) if m == 'gmv' else v for m, v in a.items()})
            for k, a in sorted(agg.items())]

# ============ 日×人群×类目 明细（曝光量与人群日总量一致） ============
def cat_weight(coh, cat, d):
    w = (W_NEW if coh == '新客' else W_OLD)[cat]
    if d == CAT_DAY and cat == CAT_DAY_CAT:
        w *= CAT_DAY_BOOST
    return w

def gen_cohort_cat():
    # 人群×日 曝光总量（来自人群×流量位表，保证两表口径一致）
    coh_day_imp = {}
    for r in CS_ROWS:
        k = (r['date'], r['cohort'])
        coh_day_imp[k] = coh_day_imp.get(k, 0) + r['imp']
    rows = []
    for d in dates():
        ds = d.isoformat()
        for coh in ('老客', '新客'):
            ws = {c: cat_weight(coh, c, d) for c in CATS}
            sw = sum(ws.values())
            tot = coh_day_imp[(ds, coh)]
            for cat in CATS:
                imp = int(round(tot * ws[cat] / sw * _jitter(f'cimp|{ds}|{coh}|{cat}', 0.025)))
                ctr = 0.068 * CTR_CAT_MOD[cat] * (NEW_CAT_CTR_FACTOR if coh == '新客' else 1.0)
                ctr *= _jitter(f'cctr|{coh}|{cat}', 0.03)
                if d in DRIFT_DAYS:
                    ctr *= POST_CTR_F[coh]
                clk = int(round(imp * ctr))
                cvr = 0.038 * (NEW_CVR_FACTOR if coh == '新客' else 1.0) * _jitter(f'ccvr|{coh}|{cat}', 0.04)
                if d in DRIFT_DAYS:
                    cvr *= POST_CVR_F[coh]
                od = int(round(clk * cvr))
                aov = AOV_CAT[cat] * (NEW_AOV_FACTOR if coh == '新客' else 1.0)
                gmv = round(od * aov * _jitter(f'caov|{ds}|{coh}|{cat}', 0.02), 2)
                rows.append(dict(date=ds, cohort=coh, cat=cat, imp=imp, clk=clk, od=od, gmv=gmv))
    return rows

CC_ROWS = gen_cohort_cat()

# ============ 聚合工具 ============
def in_days(r, days):
    return date.fromisoformat(r['date']) in days

def win_agg(rows, days, key=None):
    out = {}
    for r in rows:
        if not in_days(r, days):
            continue
        k = key(r) if key else 'ALL'
        a = out.setdefault(k, dict(imp=0, clk=0, cart=0, od=0, gmv=0.0))
        for m in ('imp', 'clk', 'cart', 'od', 'gmv'):
            if m in r:
                a[m] += r[m]
    return out

def psi(pre, post):
    s = 0.0
    for k in pre:
        a, b = pre[k], post[k]
        if a > 0 and b > 0:
            s += (b - a) * math.log(b / a)
        elif b > 0:
            s += b * math.log(b / 1e-6)
    return s

def share_map(rows, days, key):
    agg = win_agg(rows, days, key)
    tot = sum(a['imp'] for a in agg.values())
    return {k: agg[k]['imp'] / tot for k in agg}

# ============ 特征分布快照（附件03） ============
# 可由明细导出的特征：曝光商品类目分布（人群×类目表）、流量位曝光占比（日×流量位表）
cat_pre = share_map(CC_ROWS, BASE_DAYS, lambda r: r['cat'])
cat_post = share_map(CC_ROWS, DRIFT_DAYS, lambda r: r['cat'])
slot_pre = share_map(CS_ROWS, BASE_DAYS, lambda r: r['slot'])
slot_post = share_map(CS_ROWS, DRIFT_DAYS, lambda r: r['slot'])
FEATURE_SNAPSHOT = {
    '用户活跃度分层': {
        'pre':  {'高活跃(近30天≥8单)': 0.30, '中活跃(3~7单)': 0.40, '低活跃(1~2单)': 0.21, '新客(0单)': 0.09},
        'post': {'高活跃(近30天≥8单)': 0.26, '中活跃(3~7单)': 0.34, '低活跃(1~2单)': 0.16, '新客(0单)': 0.24},
    },
    '新客获客渠道分布': {
        'pre':  {'自然流量': 0.55, '付费买量': 0.20, '达人内容': 0.15, '社交分享': 0.10},
        'post': {'自然流量': 0.42, '付费买量': 0.34, '达人内容': 0.14, '社交分享': 0.10},
    },
    '曝光商品类目分布': {'pre': cat_pre, 'post': cat_post},
    '曝光商品价格带': {
        'pre':  {'<$15': 0.26, '$15~30': 0.31, '$30~60': 0.21, '$60~120': 0.14, '≥$120': 0.08},
        'post': {'<$15': 0.38, '$15~30': 0.27, '$30~60': 0.17, '$60~120': 0.12, '≥$120': 0.06},
    },
    '流量位曝光占比': {'pre': slot_pre, 'post': slot_post},
}
PSI = {k: psi(v['pre'], v['post']) for k, v in FEATURE_SNAPSHOT.items()}

def grade(p):
    return '稳定' if p < 0.05 else ('结构性漂移关注(L1)' if p < 0.15 else '显著漂移(L2)')

# ============ 核心指标聚合 ============
# 全站/流量位 基线 vs 漂移期
slot_b = win_agg(CS_ROWS, BASE_DAYS, lambda r: r['slot'])
slot_q = win_agg(CS_ROWS, DRIFT_DAYS, lambda r: r['slot'])
all_b = win_agg(CS_ROWS, BASE_DAYS)['ALL']; all_q = win_agg(CS_ROWS, DRIFT_DAYS)['ALL']
# 人群×窗口（全站）
coh_b = win_agg(CS_ROWS, BASE_DAYS, lambda r: r['cohort'])
coh_q = win_agg(CS_ROWS, DRIFT_DAYS, lambda r: r['cohort'])
# 人群×流量位×窗口
co_b = win_agg(CS_ROWS, BASE_DAYS, lambda r: (r['cohort'], r['slot']))
co_q = win_agg(CS_ROWS, DRIFT_DAYS, lambda r: (r['cohort'], r['slot']))

def m(a):
    return dict(ctr=a['clk'] / a['imp'], cvr=a['od'] / a['clk'], rpm=a['gmv'] / a['imp'] * 1000,
                imp=a['imp'], clk=a['clk'], od=a['od'], gmv=a['gmv'])

MB, MQ = m(all_b), m(all_q)
COH = {c: (m(coh_b[c]), m(coh_q[c])) for c in ('老客', '新客')}
NS_OVERALL_PRE = coh_b['新客']['imp'] / all_b['imp']
NS_OVERALL_POST = coh_q['新客']['imp'] / all_q['imp']
NS_SLOT = {s: (co_b[('新客', s)]['imp'] / slot_b[s]['imp'], co_q[('新客', s)]['imp'] / slot_q[s]['imp']) for s in SLOTS}
SLOT_CMP = {}
for s in SLOTS:
    b, q = m(slot_b[s]), m(slot_q[s])
    SLOT_CMP[s] = dict(b=b, q=q, ctr_d=q['ctr'] / b['ctr'] - 1, rpm_d=q['rpm'] / b['rpm'] - 1,
                       cvr_d=q['cvr'] / b['cvr'] - 1)
# 人群×流量位 CTR 变化（DR-05 分群核查）
CO_SLOT = {}
for s in SLOTS:
    CO_SLOT[s] = {}
    for c in ('老客', '新客'):
        b, q = m(co_b[(c, s)]), m(co_q[(c, s)])
        CO_SLOT[s][c] = dict(ctr_d=q['ctr'] / b['ctr'] - 1, rpm_d=q['rpm'] / b['rpm'] - 1,
                             cvr_d=q['cvr'] / b['cvr'] - 1,
                             ctr_b=b['ctr'], ctr_q=q['ctr'], rpm_b=b['rpm'], rpm_q=q['rpm'])
# 日级全站CTR（连续2日核查 DR-03）与日GMV（DR-06）
day_all = _agg(CS_ROWS, ['date'])
DAY_CTR = {k[0]: a['clk'] / a['imp'] for k, a in sorted(day_all.items())}
DAY_GMV = {k[0]: a['gmv'] for k, a in sorted(day_all.items())}
DAY_SLOT = _agg(CS_ROWS, ['date', 'slot'])
DAY_SLOT_CTR = {(k[0], k[1]): a['clk'] / a['imp'] for k, a in DAY_SLOT.items()}
DAY_SLOT_RPM = {(k[0], k[1]): a['gmv'] / a['imp'] * 1000 for k, a in DAY_SLOT.items()}
# 基线期日CTR均值（逐日对比用）
base_day_ctr = [DAY_CTR[d.isoformat()] for d in BASE_DAYS]
BASE_DAY_CTR = sum(base_day_ctr) / len(base_day_ctr)
DRIFT_CTR_DAILY_D = {d.isoformat(): DAY_CTR[d.isoformat()] / BASE_DAY_CTR - 1 for d in DRIFT_DAYS}
# 各流量位逐日RPM变化（DR-04：≥8%→L1；≥12%连续2日→L2；事件单元格不计入连续性）
SLOT_RPM_DAILY_D = {}
SLOT_DR04 = {}
for s in SLOTS:
    base_vals = [DAY_SLOT_RPM[(d.isoformat(), s)] for d in BASE_DAYS]
    bm = sum(base_vals) / len(base_vals)
    daily = {d.isoformat(): DAY_SLOT_RPM[(d.isoformat(), s)] / bm - 1 for d in DRIFT_DAYS}
    SLOT_RPM_DAILY_D[s] = daily
    # 连续性核查：剔除已登记事件单元格（01-12 CART）
    seq = []
    for d in DRIFT_DAYS:
        if s == 'CART' and d == CART_EVT:
            continue
        seq.append(daily[d.isoformat()] <= -0.12)
    l2 = any(seq[i] and seq[i + 1] for i in range(len(seq) - 1))
    window_d = SLOT_CMP[s]['rpm_d']
    if l2:
        SLOT_DR04[s] = 'RPM L2预警（连续≥2日降≥12%）'
    elif window_d <= -0.08:
        SLOT_DR04[s] = 'RPM L1关注'
    else:
        SLOT_DR04[s] = '未触发'
# GMV 环比（DR-06）
GMV_DOD = []
ds = dates()
for i in range(1, len(ds)):
    if ds[i] in DRIFT_DAYS:
        GMV_DOD.append((ds[i].isoformat(), DAY_GMV[ds[i].isoformat()] / DAY_GMV[ds[i - 1].isoformat()] - 1))
# 类目分布对比
CAT_SHARE = {c: (cat_pre[c], cat_post[c], cat_post[c] - cat_pre[c]) for c in CATS}
# 人群×类目 CTR（分群诊断，附件04佐证用）
cc_b = win_agg(CC_ROWS, BASE_DAYS, lambda r: (r['cohort'], r['cat']))
cc_q = win_agg(CC_ROWS, DRIFT_DAYS, lambda r: (r['cohort'], r['cat']))
CAT_COH_CTR = {}
for c in CATS:
    CAT_COH_CTR[c] = {}
    for coh in ('老客', '新客'):
        b, q = m(cc_b[(coh, c)]), m(cc_q[(coh, c)])
        CAT_COH_CTR[c][coh] = dict(ctr_b=b['ctr'], ctr_q=q['ctr'], ctr_d=q['ctr'] / b['ctr'] - 1)
# 新客漏斗（每万曝光，漂移期窗口）
nq = coh_q['新客']; nb = coh_b['新客']
FUNNEL_NEW = dict(
    pre=dict(clk=nb['clk'] / nb['imp'] * 10000, cart=nb['cart'] / nb['imp'] * 10000, od=nb['od'] / nb['imp'] * 10000),
    post=dict(clk=nq['clk'] / nq['imp'] * 10000, cart=nq['cart'] / nq['imp'] * 10000, od=nq['od'] / nq['imp'] * 10000))

# ============ 附件01 模型版本与运营事件记录 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '模型版本'
hdr = ['版本号', '类型', '上线时间', '状态', '变更说明']
rows = [
    ['rank_model_v2025.11.11', '排序模型（精排）', '2025-11-11 00:00', '已下线', '双11峰值版本：大促会场标签特征+价格带特征；排序目标CTR×CVR联合加权；双12被v2025.12.12替换'],
    ['rank_model_v2025.12.12', '排序模型（精排）', '2025-12-12 00:00', '当前线上', '双12版本：①新增新品冷启动提权特征与人群稀疏度感知特征；②排序目标升级为CTR×CVR×GMV多目标加权；③召回侧新增新客探索配额通道（recall_v2025.12.12同步上线）；上线后运行稳定，监控期内无任何模型版本变更'],
]
style_sheet(ws, hdr, rows, [24, 16, 18, 10, 95],
            '棉朵母婴跨境平台BloomBaby · 附件01 推荐模型版本与变更记录',
            notes=['口径说明：①v2025.12.12于2025-12-12全量上线，监控期（2025-12-26~2026-01-13）内无模型版本变更、无灰度实验——本次漂移与模型更新无关，属输入侧分布监控场景；②排序模型支持秒级回滚；③新客探索配额通道=召回侧为新客保留的冷启动试探流量。'])
ws2 = wb.create_sheet('同期运营事件')
hdr2 = ['日期', '时间', '事件类型', '影响范围', '说明']
rows2 = [
    ['2026-01-10', '00:00', '大促开启', '全站', '年货节大促开启（01-10~02-17），会场/氛围/满减券上线，流量量级抬升（当日曝光约为基线日1.9倍）'],
    ['2026-01-10', '10:00', '拉新投放上线', '全站·新客', '「新人专享礼包」拉新campaign上线（TikTok/信息流买量，预算为常态3倍，新人券$8），新客流量占比开始爬升——本次漂移主要驱动事件'],
    ['2026-01-12', '00:00', '拉新投放加码', '全站·新客', '新人券面额$8→$12上调+Push全量推送，新客占比进一步冲高至峰值'],
    ['2026-01-12', '20:00-22:00', '推荐模块配置错误', 'CART购物车凑单', '凑单推荐模块运营配置错误2小时，当日CART曝光较按流量系数推算值低约45%，点击/订单同比收缩；该单元格按DR-07事件剔除口径处理，不计入模型漂移判定'],
    ['2026-01-13', '00:00', '品类日运营', '纸尿裤湿巾类目', '年货节品类日-纸尿裤日：该类目曝光定向拉升（两类人群曝光份额同步放大），类目分布判定按DR-07事件口径单列说明'],
]
style_sheet(ws2, hdr2, rows2, [12, 14, 16, 18, 85],
            '棉朵母婴跨境平台BloomBaby · 附件01 同期运营事件记录',
            notes=['口径说明：①事件为运营侧已登记信息，判定时须与指标数据交叉验证；②DR-07事件剔除口径见附件05；③拉新投放事件不剔除——其本身就是漂移成因的归因证据。'])
wb.save(os.path.join(ATT, '附件01_模型版本与运营事件记录.xlsx'))

# ============ 附件02 分人群监控指标 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '日×流量位指标'
hdr = ['日期', '流量位编码', '流量位名称', '曝光PV', '点击PV', 'CTR', '加购数', '下单数', 'CVR', 'GMV(USD)', 'RPM']
data = []
for r in slot_day_rows():
    data.append([r['date'], r['slot'], r['slot_name'], r['imp'], r['clk'], '%.4f' % (r['clk'] / r['imp']),
                 r['cart'], r['od'], '%.4f' % (r['od'] / r['clk']), round(r['gmv'], 0),
                 '%.1f' % (r['gmv'] / r['imp'] * 1000)])
style_sheet(ws, hdr, data, [12, 10, 18, 12, 11, 10, 10, 10, 10, 13, 10],
            '棉朵母婴跨境平台BloomBaby · 附件02 日×流量位监控指标（2025-12-26~2026-01-13，95行）',
            notes=['口径说明：①全站四站合计USD口径；②CTR=点击PV/曝光PV、CVR=下单数/点击PV、RPM=GMV/曝光PV×1000；③覆盖趋势参考段2025-12-26~2026-01-05+对比基线2026-01-06~09（年货节前4天）+漂移期2026-01-10~13（年货节4天）；④01-12 CART含已登记配置错误事件（曝光-45%），按DR-07剔除。'])
ws2 = wb.create_sheet('日×人群×流量位')
hdr2 = ['日期', '人群', '流量位编码', '流量位名称', '曝光PV', '点击PV', 'CTR', '下单数', 'CVR', 'GMV(USD)', 'RPM', '新客曝光占比']
data2 = []
for r in sorted(CS_ROWS, key=lambda x: (x['date'], x['slot'], x['cohort'])):
    tot = sum(x['imp'] for x in CS_ROWS if x['date'] == r['date'] and x['slot'] == r['slot'])
    nsp = r['imp'] / tot if r['cohort'] == '新客' else None
    data2.append([r['date'], r['cohort'], r['slot'], r['slot_name'], r['imp'], r['clk'],
                  '%.4f' % (r['clk'] / r['imp']), r['od'], '%.4f' % (r['od'] / r['clk']),
                  round(r['gmv'], 0), '%.1f' % (r['gmv'] / r['imp'] * 1000),
                  ('%.4f' % nsp) if nsp is not None else ''])
style_sheet(ws2, hdr2, data2, [12, 8, 10, 18, 12, 11, 10, 10, 10, 13, 10, 12],
            '棉朵母婴跨境平台BloomBaby · 附件02 日×人群×流量位指标（190行，分群归因主表）',
            notes=['口径说明：①人群定义：老客=近90天有≥1笔成交；新客=注册≤7天且无历史成交（拉新campaign导入）；②"新客曝光占比"列仅在新客行给出（=新客曝光/该日该流量位总曝光），老客行留空；③本表是DR-05分群归因（辛普森悖论核查）的唯一依据：全站指标须拆至人群内复核；④2026-01-12 CART行含已登记事件，按DR-07剔除。'])
ws3 = wb.create_sheet('日×人群×类目')
hdr3 = ['日期', '人群', '一级类目', '曝光PV', '点击PV', 'CTR', '下单数', 'CVR', 'GMV(USD)', 'RPM']
data3 = []
for r in sorted(CC_ROWS, key=lambda x: (x['date'], x['cohort'], CATS.index(x['cat']))):
    data3.append([r['date'], r['cohort'], r['cat'], r['imp'], r['clk'], '%.4f' % (r['clk'] / r['imp']),
                  r['od'], '%.4f' % (r['od'] / r['clk']), round(r['gmv'], 0),
                  '%.1f' % (r['gmv'] / r['imp'] * 1000)])
style_sheet(ws3, hdr3, data3, [12, 8, 12, 12, 11, 10, 10, 10, 13, 10],
            '棉朵母婴跨境平台BloomBaby · 附件02 日×人群×一级类目指标（380行）',
            notes=['口径说明：①人群×日曝光总量与日×人群×流量位表一致（同一底表两维切分）；②用于类目级分群诊断：新客类目偏好与老客差异是类目分布漂移的直接来源；③2026-01-13纸尿裤湿巾含品类日拉升（已登记事件），类目分布判定按DR-07单列。'])
wb.save(os.path.join(ATT, '附件02_分人群监控指标.xlsx'))

# ============ 附件03 特征分布快照 ============
wb = openpyxl.Workbook()
for idx, (fname, fs) in enumerate(FEATURE_SNAPSHOT.items(), 1):
    ws = wb.active if idx == 1 else wb.create_sheet('特征%d' % idx)
    ws.title = fname[:28]
    hdr = ['分桶', '基线期占比(01-06~09)', '漂移期占比(01-10~13)', '绝对变化(pp)']
    keys = list(fs['pre'].keys())
    data = [[k, '%.3f' % fs['pre'][k], '%.3f' % fs['post'][k], '%+.1f' % ((fs['post'][k] - fs['pre'][k]) * 100)] for k in keys]
    style_sheet(ws, hdr, data, [30, 20, 20, 14],
                '棉朵母婴跨境平台BloomBaby · 附件03 特征分布快照-%s' % fname,
                notes=['口径说明：①基线期=2026-01-06~09（年货节前段，rank_model_v2025.12.12稳定运行）；②漂移期=2026-01-10~13（年货节4天）；③占比=该特征分桶在曝光样本中的占比（按曝光条数加权）；④"曝光商品类目分布"与"流量位曝光占比"与附件02对应表聚合口径一致，可交叉验证；⑤用户活跃度/价格带/新客获客渠道为特征工程侧统计口径；⑥新客获客渠道分布为"新客曝光样本内"归一化占比。'])
wb.save(os.path.join(ATT, '附件03_特征分布快照.xlsx'))

# ============ 附件04 新老客分群画像与冷启动统计 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '分群画像对比'
hdr = ['指标', '老客', '新客', '口径说明']
f_b, f_q = FUNNEL_NEW['pre'], FUNNEL_NEW['post']
rows = [
    ['曝光占比（基线期01-06~09）', '%.1f%%' % ((1 - NS_OVERALL_PRE) * 100), '%.1f%%' % (NS_OVERALL_PRE * 100), '人群曝光/全站曝光，附件02可复算'],
    ['曝光占比（漂移期01-10~13）', '%.1f%%' % ((1 - NS_OVERALL_POST) * 100), '%.1f%%' % (NS_OVERALL_POST * 100), '新客占比环比增幅%d%%' % round((NS_OVERALL_POST / NS_OVERALL_PRE - 1) * 100)],
    ['CTR（基线期）', '%.4f' % COH['老客'][0]['ctr'], '%.4f' % COH['新客'][0]['ctr'], '新客CTR天然低于老客（冷启动无历史行为特征）'],
    ['CTR（漂移期）', '%.4f' % COH['老客'][1]['ctr'], '%.4f' % COH['新客'][1]['ctr'], '两群窗口内变化均在±5%内→DR-05混合效应核查'],
    ['CVR（漂移期）', '%.4f' % COH['老客'][1]['cvr'], '%.4f' % COH['新客'][1]['cvr'], '下单/点击'],
    ['AOV（漂移期，USD）', '%.1f' % (coh_q['老客']['gmv'] / coh_q['老客']['od']), '%.1f' % (coh_q['新客']['gmv'] / coh_q['新客']['od']), '新客被低价引流款吸引，客单价显著更低'],
    ['特征覆盖率', '96%', '41%', '有可计算行为特征（近90天曝光/点击/加购序列非空）的用户占比——新客特征稀疏是CTR低的根因'],
    ['人均历史曝光商品数（90天）', '152', '7', '特征工程侧统计'],
    ['人均历史订单数（90天）', '4.6', '0', '新客定义为0单'],
    ['新客曝光中冷启动提权池占比', '—', '12.4%', 'v2025.12.12新品冷启动提权特征命中的曝光条数占比'],
    ['新客7日留存率', '18.6%（基线期入群）', '13.9%（漂移期入群）', '买量放量后新客质量下降信号（留存=注册后第7日仍有访问）'],
]
style_sheet(ws, hdr, rows, [34, 18, 22, 70],
            '棉朵母婴跨境平台BloomBaby · 附件04 新老客分群画像与冷启动统计',
            notes=['口径说明：①人群定义同附件02；②CTR/CVR/AOV行由附件02人群表聚合复算；③特征覆盖率/留存率为用户侧口径，不参与DR-01~08数值判定，用于冷启动归因与工单输入。'])
ws2 = wb.create_sheet('新客渠道与漏斗')
hdr2 = ['维度', '分桶/环节', '基线期(01-06~09)', '漂移期(01-10~13)', '说明']
rows2 = [
    ['获客渠道分布', '自然流量', '55.0%', '42.0%', '与附件03"新客获客渠道分布"一致'],
    ['获客渠道分布', '付费买量', '20.0%', '34.0%', '「新人专享礼包」投放直接来源'],
    ['获客渠道分布', '达人内容', '15.0%', '14.0%', ''],
    ['获客渠道分布', '社交分享', '10.0%', '10.0%', ''],
    ['新客漏斗（每万曝光）', '点击', '%.0f' % f_b['clk'], '%.0f' % f_q['clk'], '新客CTR=%.4f→%.4f' % (COH['新客'][0]['ctr'], COH['新客'][1]['ctr'])],
    ['新客漏斗（每万曝光）', '加购', '%.0f' % f_b['cart'], '%.0f' % f_q['cart'], ''],
    ['新客漏斗（每万曝光）', '下单', '%.0f' % f_b['od'], '%.0f' % f_q['od'], ''],
]
style_sheet(ws2, hdr2, rows2, [20, 14, 16, 16, 55],
            '棉朵母婴跨境平台BloomBaby · 附件04 新客渠道构成与转化漏斗',
            notes=['口径说明：①渠道分布=新客曝光样本内占比，与附件03同名特征一致；②漏斗由附件02人群表聚合。'])
wb.save(os.path.join(ATT, '附件04_新老客分群画像与冷启动统计.xlsx'))

# ============ 附件05 漂移监控规则与处置预案 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '漂移判定规则'
hdr = ['规则编号', '监控对象', '判定条件', '级别', '处置动作']
rows = [
    ['DR-01', '特征分布PSI', 'PSI<0.05→稳定；0.05≤PSI<0.15→结构性漂移关注(L1)；PSI≥0.15→显著漂移(L2)', 'L1/L2', 'L1：纳入日报观察+归因分析；L2：触发特征干预评估'],
    ['DR-02', '人群结构绝对变化', '单一人群分桶曝光占比绝对变化≥10pp→结构性漂移关注(L1)，不受DR-01 PSI分级限制', 'L1', '核查人群流量构成变化来源（投放/渠道/自然）'],
    ['DR-03', '全站CTR', '较基线(01-06~09)下降≥8%且连续2日→L1预警', 'L1', '先执行DR-05分群归因核查，再决定是否定位模型链路'],
    ['DR-04', '流量位RPM', '较基线下降≥8%→L1关注；下降≥12%且连续2日→L2预警', 'L1/L2', 'L1：观察+归因；L2：评估该流量位流量再分配干预'],
    ['DR-05', '分群归因（辛普森核查）', '全站或流量位指标触发告警时，强制按新老客分群复核：各分群内同指标相对变化均在±5%以内→判定「人群混合效应（辛普森悖论）」，非模型质量漂移，告警降级为结构性观察(L1-观察)并转冷启动策略工单；任一分群内恶化超±5%→保留原告警级别，模型归因成立', '判定规则', '混合效应：人群结构归因+冷启动工单；分群恶化：定位该分群链路'],
    ['DR-06', '全站GMV', '全站日GMV连续3日环比下降≥15%→L3重大预警，启动回滚评估', 'L3', '启动秒级回滚至上一稳定版本+复盘'],
    ['DR-07', '事件剔除口径', '已登记运营事件（附件01）影响的流量位/类目×日期单元格，判定指标阈值时按事件剔除口径处理：该单元格指标不计入模型漂移判定，事件影响单独量化；拉新投放类事件不剔除，其本身为漂移归因证据', '—', '事件影响单独量化，不归因模型'],
    ['DR-08', '监控窗口', '漂移期监控窗口=2026-01-10~13（4天）；对比基线=2026-01-06~09（年货节前4天）；更早基线=2025-12-26~2026-01-05仅作趋势参考', '—', '窗口选择保证模型版本一致、紧邻大促'],
    ['DR-09', '新客冷启动专项', '新客曝光占比≥20%或较基线增幅≥100%→强制启动DR-05分群归因+冷启动策略核查（特征覆盖率/冷启动提权池有效性/新客质量）', '专项', '输出冷启动策略工单：探索配额/新人引导/买量质量复盘'],
]
style_sheet(ws, hdr, rows, [10, 22, 66, 10, 42],
            '棉朵母婴跨境平台BloomBaby · 附件05 漂移监控判定规则（DR-01~09，2026-01-10年货节版）',
            notes=['口径说明：①PSI=Σ(漂移期占比-基线期占比)×ln(漂移期占比/基线期占比)，按特征分桶计算；②"连续N日"按自然日判定；③DR-05是本监控周期区别于常规漂移判定的核心规则：人群结构剧变时全站告警≠模型漂移；④本规则为监控判定唯一依据。'])
ws2 = wb.create_sheet('处置预案')
hdr2 = ['级别', '触发条件', '处置动作', '时限', '责任方']
rows2 = [
    ['L1关注', '单项指标触发L1', '纳入日报+48h归因分析，输出归因结论', '48h', '算法运营+模型工程'],
    ['L1-观察', 'DR-05判定人群混合效应', '原告警降级为结构性观察，转冷启动策略工单，不下模型干预', '48h', '算法运营+增长运营'],
    ['L2预警', '特征PSI≥0.15或流量位RPM连续2日降≥12%', '特征干预评估（输入分布适配/重采样/探索配额），提交灰度验证', '24h', '算法运营负责人审批'],
    ['L3重大', '全站GMV连续3日环比降≥15%', '秒级回滚至上一稳定版本，启动复盘', '即时', '算法负责人+Oncall'],
    ['观察', '未触发L1~L3', '维持监控，72h后复评', '72h', '算法运营'],
]
style_sheet(ws2, hdr2, rows2, [10, 44, 52, 10, 26],
            '棉朵母婴跨境平台BloomBaby · 附件05 漂移处置预案',
            notes=['口径说明：①冷启动策略工单=探索配额调整/新人引导链路/买量质量复盘三项必选动作；②干预方案须灰度验证后推广；③混合效应场景禁止直接回滚或改模型目标。'])
wb.save(os.path.join(ATT, '附件05_漂移监控规则与处置预案.xlsx'))

# ============ deliverable：推荐模型年货节冷启动漂移监控报告 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = 'PSI特征分布'
hdr = ['特征', '对比口径', 'PSI值', 'DR-01分级', '主要漂移分桶', '判定']
psi_rows = []
for fname, fs in FEATURE_SNAPSHOT.items():
    p = PSI[fname]
    top = sorted(fs['pre'], key=lambda k: -abs((fs['post'][k] - fs['pre'][k]) * math.log(fs['post'][k] / fs['pre'][k])))[:3]
    topstr = '；'.join('%s %.3f→%.3f' % (k, fs['pre'][k], fs['post'][k]) for k in top)
    psi_rows.append([fname, '01-06~09 vs 01-10~13', '%.4f' % p, grade(p), topstr,
                     'L2' if p >= 0.15 else ('L1' if p >= 0.05 else '通过')])
style_sheet(ws, hdr, psi_rows, [18, 20, 10, 20, 62, 8],
            '棉朵BloomBaby · 年货节特征分布PSI监控（基线=01-06~09）',
            notes=['口径说明：①PSI=Σ(post-pre)×ln(post/pre)；②分级按附件05 DR-01：<0.05稳定/0.05~0.15 L1/≥0.15 L2；③人群结构另按DR-02绝对变化规则判定。'])

ws2 = wb.create_sheet('人群结构与新客专项')
hdr2 = ['流量位', '新客曝光占比(基线)', '新客曝光占比(漂移期)', '绝对变化(pp)', 'DR-02/09判定']
data2 = []
for s in SLOTS:
    pre, post = NS_SLOT[s]
    data2.append([SLOTS[s], '%.1f%%' % (pre * 100), '%.1f%%' % (post * 100),
                  '%+.1fpp' % ((post - pre) * 100),
                  'L1(≥10pp)' if (post - pre) >= 0.10 else '未触发'])
data2.append(['全站合计', '%.1f%%' % (NS_OVERALL_PRE * 100), '%.1f%%' % (NS_OVERALL_POST * 100),
              '%+.1fpp' % ((NS_OVERALL_POST - NS_OVERALL_PRE) * 100),
              'L1+DR-09专项（占比≥20%且增幅≥100%）'])
style_sheet(ws2, hdr2, data2, [20, 20, 20, 14, 34],
            '棉朵BloomBaby · 人群结构变化监控（新客曝光占比）',
            notes=['口径说明：①占比=新客曝光/对应口径总曝光（附件02人群表聚合）；②DR-02：单人群分桶绝对变化≥10pp→L1；③DR-09：全站新客占比≥20%或增幅≥100%→强制分群归因+冷启动核查。'])

ws3 = wb.create_sheet('流量位指标对比')
hdr3 = ['流量位', '基线CTR', '漂移期CTR', 'CTR变化', '基线RPM', '漂移期RPM', 'RPM变化', 'DR-04判定']
data3 = []
for s in SLOTS:
    c = SLOT_CMP[s]
    data3.append([SLOTS[s], '%.4f' % c['b']['ctr'], '%.4f' % c['q']['ctr'], '%+.1f%%' % (c['ctr_d'] * 100),
                  '%.1f' % c['b']['rpm'], '%.1f' % c['q']['rpm'], '%+.1f%%' % (c['rpm_d'] * 100),
                  SLOT_DR04[s]])
data3.append(['全站', '%.4f' % MB['ctr'], '%.4f' % MQ['ctr'], '%+.1f%%' % ((MQ['ctr'] / MB['ctr'] - 1) * 100),
              '%.1f' % MB['rpm'], '%.1f' % MQ['rpm'], '%+.1f%%' % ((MQ['rpm'] / MB['rpm'] - 1) * 100),
              '全站CTR L1（DR-03≥8%%连续%d日）→转DR-05' % sum(1 for v in DRIFT_CTR_DAILY_D.values() if v <= -0.08)])
style_sheet(ws3, hdr3, data3, [18, 10, 10, 10, 10, 10, 10, 34],
            '棉朵BloomBaby · 流量位指标 基线(01-06~09) vs 漂移期(01-10~13)',
            notes=['口径说明：①窗口合并值；②CART×01-12单元格含已登记事件（DR-07剔除后判定）；③全站CTR触发DR-03后按规则强制进入DR-05分群归因。'])

ws4 = wb.create_sheet('分群归因-辛普森核查')
hdr4 = ['流量位', '老客CTR变化', '新客CTR变化', '老客RPM变化', '新客RPM变化', '分群内均≤±5%', 'DR-05判定']
data4 = []
for s in SLOTS:
    o, n = CO_SLOT[s]['老客'], CO_SLOT[s]['新客']
    within = max(abs(o['ctr_d']), abs(n['ctr_d']), abs(o['rpm_d']), abs(n['rpm_d'])) <= 0.05
    data4.append([SLOTS[s], '%+.1f%%' % (o['ctr_d'] * 100), '%+.1f%%' % (n['ctr_d'] * 100),
                  '%+.1f%%' % (o['rpm_d'] * 100), '%+.1f%%' % (n['rpm_d'] * 100),
                  '是' if within else '否',
                  '人群混合效应' if within else '分群恶化(保留告警)'])
all_within = abs(COH['老客'][1]['ctr'] / COH['老客'][0]['ctr'] - 1) <= 0.05 and \
             abs(COH['新客'][1]['ctr'] / COH['新客'][0]['ctr'] - 1) <= 0.05
data4.append(['全站', '%+.1f%%' % ((COH['老客'][1]['ctr'] / COH['老客'][0]['ctr'] - 1) * 100),
              '%+.1f%%' % ((COH['新客'][1]['ctr'] / COH['新客'][0]['ctr'] - 1) * 100),
              '—', '—',
              '是' if all_within else '否',
              '人群混合效应→降级L1-观察，转冷启动工单' if all_within else '分群恶化'])
style_sheet(ws4, hdr4, data4, [18, 12, 12, 12, 12, 14, 40],
            '棉朵BloomBaby · DR-05 分群归因核查（辛普森悖论检验）',
            notes=['口径说明：①分群内CTR/RPM相对变化=漂移期窗口值/基线窗口值-1（附件02人群表聚合）；②全部人群×流量位分群内变化在±5%内→全站CTR/各流量位RPM下降由人群结构变化（低CTR低RPM新客占比骤升）解释，非模型质量漂移；③辛普森悖论：分群稳定而加总恶化。'])

ws5 = wb.create_sheet('类目曝光分布对比')
hdr5 = ['一级类目', '基线曝光份额', '漂移期曝光份额', '份额变化', '老客CTR变化', '新客CTR变化', '说明']
data5 = []
for c in CATS:
    pre, post, d = CAT_SHARE[c]
    note = ''
    if c == CAT_DAY_CAT:
        note = '新客引流款集中+01-13品类日拉升（事件单列）'
    elif d < -0.01:
        note = '高客单/决策长类目，新客占比低被稀释'
    data5.append([c, '%.2f%%' % (pre * 100), '%.2f%%' % (post * 100), '%+.2fpp' % (d * 100),
                  '%+.1f%%' % (CAT_COH_CTR[c]['老客']['ctr_d'] * 100),
                  '%+.1f%%' % (CAT_COH_CTR[c]['新客']['ctr_d'] * 100), note])
style_sheet(ws5, hdr5, data5, [14, 14, 14, 12, 12, 12, 50],
            '棉朵BloomBaby · 类目曝光分布与分群CTR（基线 vs 漂移期）',
            notes=['口径说明：①曝光份额由附件02人群×类目表聚合，与附件03类目特征一致；②类目CTR在两个人群内均基本稳定→类目分布变化为人群偏好差异+品类日事件叠加，非模型排序偏差。'])

ws6 = wb.create_sheet('告警汇总与结论')
alerts = [
    ['DR-01/PSI', '用户活跃度分层', 'PSI=%.4f' % PSI['用户活跃度分层'], '≥0.15', '显著漂移(L2)', '新客(0单)桶9%→24%，输入人群结构剧变'],
    ['DR-01/PSI', '新客获客渠道分布', 'PSI=%.4f' % PSI['新客获客渠道分布'], '0.05~0.15', '结构性漂移关注(L1)', '付费买量20%→34%、自然55%→42%，与拉新campaign一致'],
    ['DR-01/PSI', '曝光商品类目分布', 'PSI=%.4f' % PSI['曝光商品类目分布'], grade(PSI['曝光商品类目分布']), '按值分级', '纸尿裤湿巾引流款份额上升，叠加01-13品类日事件'],
    ['DR-01/PSI', '曝光商品价格带', 'PSI=%.4f' % PSI['曝光商品价格带'], '0.05~0.15', '结构性漂移关注(L1)', '<$15档26%→38%，新客低价偏好'],
    ['DR-02/绝对变化', '全站新客曝光占比', '%.1f%%→%.1f%%' % (NS_OVERALL_PRE * 100, NS_OVERALL_POST * 100), '%+.1fpp' % ((NS_OVERALL_POST - NS_OVERALL_PRE) * 100), '结构性漂移关注(L1)', '增幅%d%%；DR-09专项同步触发' % round((NS_OVERALL_POST / NS_OVERALL_PRE - 1) * 100)],
    ['DR-03/全站CTR', '全站', '%.4f→%.4f' % (MB['ctr'], MQ['ctr']), '%+.1f%%' % ((MQ['ctr'] / MB['ctr'] - 1) * 100), 'L1触发→DR-05降级', '01-11~13连续3日≥8%；分群核查后判人群混合效应'],
    ['DR-04/RPM', 'FEED/SRP/PDP', 'RPM ' + ' / '.join('%+.1f%%' % (SLOT_CMP[s]['rpm_d'] * 100) for s in ('FEED','SRP','PDP')), '≥12%连续≥2日', 'L2预警×3→DR-05核查', '人群内RPM变化≤±5%，降级L1-观察'],
    ['DR-04/RPM', 'CART/DONE', 'RPM ' + ' / '.join('%+.1f%%' % (SLOT_CMP[s]['rpm_d'] * 100) for s in ('CART','DONE')), '≥8%未连续破12%', 'L1关注×2→DR-05核查', 'CART×01-12事件单元格剔除后未连续'],
    ['DR-06/全站GMV', '全站', '日均GMV %.2fM→%.2fM' % (MB['gmv'] / 4e6, MQ['gmv'] / 4e6), '%+.1f%%' % ((MQ['gmv'] / MB['gmv'] - 1) * 100), '未触发', 'GMV增长，不满足L3回滚条件'],
    ['DR-07/事件剔除', 'CART×01-12 / 纸尿裤×01-13', '配置错误-45% / 品类日拉升', '—', '事件单列', '不计入模型漂移判定'],
    ['DR-09/冷启动专项', '新客冷启动', '覆盖率41%%，留存13.9%%，CTR %.4f' % COH['新客'][1]['ctr'], '—', '工单触发', '新客CTR较老客低%d%%，特征覆盖率41%%' % round((1 - COH['新客'][1]['ctr'] / COH['老客'][1]['ctr']) * 100)],
]
style_sheet(ws6, ['规则', '对象', '指标', '幅度', '级别', '说明'], alerts, [16, 20, 24, 12, 24, 52],
            '棉朵BloomBaby · 漂移告警汇总与监控结论（2026-01-14判定）',
            notes=['口径说明：①判定按附件05 DR-01~09；②结论=输入侧人群结构漂移（先验漂移），非模型质量漂移，不回滚；DR-05混合效应成立后原CTR/RPM告警降级为L1-观察；③冷启动策略工单：探索配额评估/新人引导链路/买量质量复盘，72h复评。'])
wb.save(os.path.join(DEL, '推荐模型年货节冷启动漂移监控报告.xlsx'))

# ============ stats.json ============
stats = dict(
    window=dict(data_range='2025-12-26~2026-01-13', baseline='2026-01-06~09', drift='2026-01-10~13'),
    psi={k: round(v, 4) for k, v in PSI.items()},
    psi_grade={k: grade(v) for k, v in PSI.items()},
    new_share=dict(overall_pre=round(NS_OVERALL_PRE, 4), overall_post=round(NS_OVERALL_POST, 4),
                   delta_pp=round((NS_OVERALL_POST - NS_OVERALL_PRE) * 100, 1),
                   growth_pct=round((NS_OVERALL_POST / NS_OVERALL_PRE - 1) * 100, 0),
                   per_slot={s: [round(NS_SLOT[s][0], 4), round(NS_SLOT[s][1], 4)] for s in SLOTS}),
    overall=dict(ctr_b=round(MB['ctr'], 4), ctr_q=round(MQ['ctr'], 4),
                 ctr_d=round(MQ['ctr'] / MB['ctr'] - 1, 4),
                 ctr_daily_d=DRIFT_CTR_DAILY_D,
                 rpm_b=round(MB['rpm'], 1), rpm_q=round(MQ['rpm'], 1),
                 gmv_b=round(MB['gmv'], 0), gmv_q=round(MQ['gmv'], 0),
                 gmv_d=round(MQ['gmv'] / MB['gmv'] - 1, 4),
                 gmv_dod={k: round(v, 4) for k, v in GMV_DOD}),
    cohort={c: dict(ctr_b=round(COH[c][0]['ctr'], 4), ctr_q=round(COH[c][1]['ctr'], 4),
                    ctr_d=round(COH[c][1]['ctr'] / COH[c][0]['ctr'] - 1, 4),
                    cvr_b=round(COH[c][0]['cvr'], 4), cvr_q=round(COH[c][1]['cvr'], 4),
                    aov_q=round(coh_q[c]['gmv'] / coh_q[c]['od'], 1)) for c in ('老客', '新客')},
    slot_cmp={s: dict(ctr_b=round(c['b']['ctr'], 4), ctr_q=round(c['q']['ctr'], 4),
                      ctr_d=round(c['ctr_d'], 4), rpm_b=round(c['b']['rpm'], 1),
                      rpm_q=round(c['q']['rpm'], 1), rpm_d=round(c['rpm_d'], 4),
                      old_ctr_d=round(CO_SLOT[s]['老客']['ctr_d'], 4),
                      new_ctr_d=round(CO_SLOT[s]['新客']['ctr_d'], 4),
                      old_rpm_d=round(CO_SLOT[s]['老客']['rpm_d'], 4),
                      new_rpm_d=round(CO_SLOT[s]['新客']['rpm_d'], 4),
                      old_cvr_d=round(CO_SLOT[s]['老客']['cvr_d'], 4),
                      new_cvr_d=round(CO_SLOT[s]['新客']['cvr_d'], 4)) for s, c in SLOT_CMP.items()},
    slot_rpm_daily_d={s: {k: round(v, 4) for k, v in d.items()} for s, d in SLOT_RPM_DAILY_D.items()},
    slot_dr04=SLOT_DR04,
    cat_share={c: [round(p, 4), round(q, 4), round(d * 100, 2)] for c, (p, q, d) in CAT_SHARE.items()},
    cat_psi=round(psi(cat_pre, cat_post), 4),
    cart_event=dict(date='2026-01-12', slot='CART', imp_drop=CART_EVT_F),
    cat_day_event=dict(date='2026-01-13', cat=CAT_DAY_CAT, boost=CAT_DAY_BOOST),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('OK att=%d del=%d' % (len([f for f in os.listdir(ATT) if f.endswith('.xlsx')]),
                            len([f for f in os.listdir(DEL) if f.endswith('.xlsx')])))
print('PSI:', {k: round(v, 4) for k, v in PSI.items()})
print('newshare %.4f→%.4f (+%.1fpp, +%d%%)' % (NS_OVERALL_PRE, NS_OVERALL_POST,
      (NS_OVERALL_POST - NS_OVERALL_PRE) * 100, (NS_OVERALL_POST / NS_OVERALL_PRE - 1) * 100))
print('allCTR %.4f→%.4f (%+.1f%%)  daily_d=%s' % (MB['ctr'], MQ['ctr'],
      (MQ['ctr'] / MB['ctr'] - 1) * 100, {k: round(v, 3) for k, v in DRIFT_CTR_DAILY_D.items()}))
print('cohort ctr_d:', {c: round(COH[c][1]['ctr'] / COH[c][0]['ctr'] - 1, 4) for c in COH})
for s in SLOTS:
    c = SLOT_CMP[s]
    print(' slot %s CTR%+.1f%% RPM%+.1f%% | old%+.1f%% new%+.1f%% | ns %.0f%%→%.0f%%' % (
        s, c['ctr_d'] * 100, c['rpm_d'] * 100, CO_SLOT[s]['老客']['ctr_d'] * 100,
        CO_SLOT[s]['新客']['ctr_d'] * 100, NS_SLOT[s][0] * 100, NS_SLOT[s][1] * 100))
for s in SLOTS:
    print(' rpm daily %s:' % s, {k: round(v, 3) for k, v in SLOT_RPM_DAILY_D[s].items()}, '->', SLOT_DR04[s])
print('gmv dod:', {k: round(v, 3) for k, v in GMV_DOD})
print('cat share top:', sorted(CAT_SHARE.items(), key=lambda x: -abs(x[1][2]))[:4])
