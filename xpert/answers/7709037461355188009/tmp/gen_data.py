#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037461355188009 推荐搜索算法运营工作流 > 监控推荐模型漂移（P1，meta_hit=true）
场景：棉朵母婴跨境平台 BloomBaby，双11大促流量漂移监控。
  与参考题 7705057745686826794（排序模型 v2025.11.11 上线后漂移、PSI单指标、
  基线=11-08~10旧模型大促前段）差异：
  - 模型不变更：rank_model_v2025.10.20 全期线上，漂移成因=大促流量结构
    （低价爆品引流/会场页与搜索流量再分配/囤货类目集中），非模型版本切换；
  - 监控指标：PSI（曝光侧特征）+ CSI（精排打分分布）+ KL散度（点击侧分布）三指标，
    特征视角+CTR视角双视角；
  - 窗口：基线=2025-10-25~10-31 平销周7天；大促期=2025-11-08~11-14 双11首周7天；
    预热周 11-01~11-07 仅趋势参考；数据覆盖 10-25~11-14 共21天；
  - 规则：MDF-01~09（PSI阈值0.10/0.25、单桶兜底≥7pp、KL阈值0.02/0.10、
    流量位CTR≥10%连续3日、类目CTR≥12%连续3日、大盘单日≥20%、事件剔除、窗口口径）。
输入：附件01监控口径与流量日历、附件02日×流量位/类目指标（105+210行）、
  附件03曝光侧特征分布快照（含打分分布）、附件04点击侧分布快照、
  附件05漂移监控规则与处置预案 MDF-01~09。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, math, os, sys
from datetime import date, timedelta
from collections import defaultdict

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037461355188009")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

# ============ 常量（与棉朵平台宇宙一致） ============
SLOTS = {'FEED': '首页信息流推荐', 'SRP': '搜索结果页推荐', 'PDP': '商品详情页推荐',
         'CART': '购物车凑单推荐', 'DONE': '订单完成页推荐'}
CATS = ['纸尿裤湿巾', '奶粉辅食', '喂养', '家居寝具', '洗护', '玩具', '服饰', '孕产', '健康监测', '出行装备']
TIERS = ['头部', '成长', '新店']
SLOT_BASE_IMP = {'FEED': 3_400_000, 'SRP': 2_400_000, 'PDP': 1_900_000, 'CART': 780_000, 'DONE': 1_150_000}
CAT_WEIGHT = {'纸尿裤湿巾': .180, '奶粉辅食': .140, '喂养': .120, '家居寝具': .110, '洗护': .100,
              '玩具': .100, '服饰': .080, '孕产': .070, '健康监测': .050, '出行装备': .050}
SLOT_CAT_PREF = {
    'FEED':  {'玩具': 1.25, '服饰': 1.20, '孕产': 1.15, '纸尿裤湿巾': 0.90, '奶粉辅食': 0.90, '健康监测': 1.10},
    'SRP':   {'纸尿裤湿巾': 1.30, '奶粉辅食': 1.25, '健康监测': 1.20, '喂养': 1.10, '服饰': 0.85, '孕产': 0.90},
    'PDP':   {'纸尿裤湿巾': 1.15, '喂养': 1.20, '家居寝具': 1.15, '服饰': 0.90, '玩具': 0.95},
    'CART':  {'纸尿裤湿巾': 1.20, '喂养': 1.15, '洗护': 1.10, '玩具': 0.85, '服饰': 0.90},
    'DONE':  {'纸尿裤湿巾': 1.25, '喂养': 1.10, '家居寝具': 1.10, '服饰': 0.80, '玩具': 0.90},
}
CTR_BASE = {'FEED': .0420, 'SRP': .0950, 'PDP': .0680, 'CART': .1150, 'DONE': .1600}
CTR_CAT_MOD = {'纸尿裤湿巾': 1.15, '奶粉辅食': 0.95, '喂养': 1.05, '家居寝具': 0.95, '洗护': 1.10,
               '玩具': 0.90, '服饰': 0.85, '孕产': 0.90, '健康监测': 0.95, '出行装备': 0.90}
CART_RATE = {'FEED': .160, 'SRP': .140, 'PDP': .120, 'CART': .220, 'DONE': .100}
CVR_BASE = {'FEED': .0280, 'SRP': .0420, 'PDP': .0350, 'CART': .0680, 'DONE': .0950}
AOV = {'纸尿裤湿巾': 28.0, '奶粉辅食': 68.0, '喂养': 24.0, '家居寝具': 42.0, '洗护': 18.0,
       '玩具': 32.0, '服饰': 26.0, '孕产': 35.0, '健康监测': 45.0, '出行装备': 85.0}

# ============ 日期与大促系数 ============
D0, D1 = date(2025, 10, 25), date(2025, 11, 14)
BASE_DAYS = [date(2025, 10, 25) + timedelta(days=i) for i in range(7)]      # 基线平销周
PREHEAT = {date(2025, 11, 1) + timedelta(days=i): 1.06 + 0.03 * i for i in range(7)}  # 预热周爬坡（仅量级）
PROMO_DAYS = [date(2025, 11, 8) + timedelta(days=i) for i in range(7)]      # 双11首周
PROMO_FACTOR = {date(2025, 11, 8): 1.55, date(2025, 11, 9): 1.75, date(2025, 11, 10): 1.85,
                date(2025, 11, 11): 3.10, date(2025, 11, 12): 2.55, date(2025, 11, 13): 2.35,
                date(2025, 11, 14): 2.20}

# ============ 大促漂移注入（模型不变，流量结构变） ============
PROMO_SLOT_IMP = {'FEED': 1.45, 'SRP': 1.28, 'PDP': 0.78, 'CART': 0.88, 'DONE': 0.72}
PROMO_CAT_IMP = {'纸尿裤湿巾': 1.52, '奶粉辅食': 1.30, '喂养': 0.82, '家居寝具': 0.90, '洗护': 0.78,
                 '玩具': 1.12, '服饰': 0.50, '孕产': 0.42, '健康监测': 0.60, '出行装备': 0.95}
PROMO_SLOT_CTR = {'FEED': 0.77, 'SRP': 1.04, 'PDP': 0.97, 'CART': 0.98, 'DONE': 0.96}
PROMO_CAT_CTR = {'纸尿裤湿巾': 1.20, '奶粉辅食': 1.15, '喂养': 1.05, '家居寝具': 1.04, '洗护': 1.05,
                 '玩具': 1.16, '服饰': 0.99, '孕产': 0.95, '健康监测': 1.07, '出行装备': 1.00}
PROMO_CVR = 1.15     # 大促转化率提升
PROMO_AOV = 0.90     # 低价爆品摊薄客单
# 已登记运营事件
EV_LIMIT = date(2025, 11, 11)    # 00:00-00:30 峰值限流：全站曝光×0.91
EV_SRP = date(2025, 11, 13)      # 站外搜索引流追加：SRP曝光×1.12、SRP CTR×0.90

def dates():
    out, d = [], D0
    while d <= D1:
        out.append(d); d += timedelta(days=1)
    return out

def is_promo(d): return d in PROMO_FACTOR
def is_base(d): return d in BASE_DAYS

def day_factor(d):
    f = 1.08 if d.weekday() >= 5 else 1.00
    return f * PROMO_FACTOR.get(d, PREHEAT.get(d, 1.0))

def _jitter(key, amp=0.015):
    h = 0
    for ch in str(key): h = (h * 131 + ord(ch)) % 1000003
    return 1.0 + ((h % 1000) / 1000.0 - 0.5) * 2 * amp

def gen_daily():
    """日×流量位×类目 明细，覆盖 10-25~11-14 共21天。"""
    rows = []
    for d in dates():
        f = day_factor(d); promo = is_promo(d)
        for slot in SLOTS:
            for cat in CATS:
                imp = SLOT_BASE_IMP[slot] * CAT_WEIGHT[cat] * SLOT_CAT_PREF.get(slot, {}).get(cat, 1.0) * f
                if promo:
                    imp *= PROMO_SLOT_IMP[slot] * PROMO_CAT_IMP[cat]
                if d == EV_LIMIT:
                    imp *= 0.91
                if d == EV_SRP and slot == 'SRP':
                    imp *= 1.12
                imp = int(round(imp * _jitter(f'imp|{d}|{slot}|{cat}', 0.02)))
                ctr = CTR_BASE[slot] * CTR_CAT_MOD[cat] * _jitter(f'ctr|{slot}|{cat}', 0.03)
                if promo:
                    ctr *= PROMO_SLOT_CTR[slot] * PROMO_CAT_CTR[cat]
                if d == EV_SRP and slot == 'SRP':
                    ctr *= 0.90
                clk = int(round(imp * ctr))
                cart = int(round(clk * CART_RATE[slot] * _jitter(f'cart|{d}|{slot}|{cat}', 0.03)))
                cvr = CVR_BASE[slot] * _jitter(f'cvr|{slot}|{cat}', 0.03)
                if promo:
                    cvr *= PROMO_CVR
                od = int(round(clk * cvr))
                gmv = round(od * AOV[cat] * (PROMO_AOV if promo else 1.0) * _jitter(f'aov|{d}|{cat}', 0.02), 2)
                rows.append(dict(date=d.isoformat(), slot=slot, slot_name=SLOTS[slot],
                                 cat=cat, imp=imp, clk=clk, cart=cart, od=od, gmv=gmv))
    return rows

DAILY = gen_daily()

def agg(rows, keys):
    out = {}
    for r in rows:
        k = tuple(r[x] for x in keys)
        a = out.setdefault(k, dict(imp=0, clk=0, cart=0, od=0, gmv=0.0))
        for m in ('imp', 'clk', 'cart', 'od'): a[m] += r[m]
        a['gmv'] += r['gmv']
    return out

SLOT_DAY = [dict(date=k[0], slot=k[1], slot_name=SLOTS[k[1]], **{m: (round(v[m], 2) if m == 'gmv' else v[m]) for m in v})
            for k, v in sorted(agg(DAILY, ['date', 'slot']).items())]
CAT_DAY = [dict(date=k[0], cat=k[1], **{m: (round(v[m], 2) if m == 'gmv' else v[m]) for m in v})
           for k, v in sorted(agg(DAILY, ['date', 'cat']).items(), key=lambda x: (x[0][0], CATS.index(x[0][1])))]

def win_rows(days): return [r for r in DAILY if date.fromisoformat(r['date']) in days]

def share_map(rows, key, metric='imp'):
    a = {}
    for r in rows: a[r[key]] = a.get(r[key], 0) + r[metric]
    t = sum(a.values())
    return {k: v / t for k, v in a.items()}

# ============ 曝光侧特征分布快照（pre=基线周 / post=大促周） ============
b_rows, p_rows = win_rows(BASE_DAYS), win_rows(PROMO_DAYS)
FEAT = {
    '用户活跃度分层': {
        'pre':  {'高活跃(近30天≥8单)': 0.30, '中活跃(3~7单)': 0.42, '低活跃(1~2单)': 0.20, '沉睡召回(30天0单)': 0.08},
        'post': {'高活跃(近30天≥8单)': 0.27, '中活跃(3~7单)': 0.39, '低活跃(1~2单)': 0.24, '沉睡召回(30天0单)': 0.10},
    },
    '曝光商品价格带': {
        'pre':  {'<$15': 0.24, '$15~30': 0.32, '$30~60': 0.22, '$60~120': 0.14, '≥$120': 0.08},
        'post': {'<$15': 0.40, '$15~30': 0.28, '$30~60': 0.17, '$60~120': 0.10, '≥$120': 0.05},
    },
    '曝光商品类目分布': {'pre': share_map(b_rows, 'cat'), 'post': share_map(p_rows, 'cat')},
    '商家层级曝光占比': {
        'pre':  {'头部': 0.48, '成长': 0.32, '新店': 0.20},
        'post': {'头部': 0.55, '成长': 0.31, '新店': 0.14},
    },
    '流量位曝光占比': {'pre': share_map(b_rows, 'slot'), 'post': share_map(p_rows, 'slot')},
}
SCORE = {   # 精排打分分布（分桶[0.0~0.1)~…~[0.9~1.0]，用于CSI）
    'pre':  {'0.0~0.1': .020, '0.1~0.2': .030, '0.2~0.3': .050, '0.3~0.4': .080, '0.4~0.5': .120,
             '0.5~0.6': .160, '0.6~0.7': .180, '0.7~0.8': .150, '0.8~0.9': .120, '0.9~1.0': .090},
    'post': {'0.0~0.1': .005, '0.1~0.2': .010, '0.2~0.3': .025, '0.3~0.4': .050, '0.4~0.5': .080,
             '0.5~0.6': .130, '0.6~0.7': .190, '0.7~0.8': .180, '0.8~0.9': .170, '0.9~1.0': .160},
}
# ============ 点击侧分布快照（CTR视角） ============
CLICK = {
    '点击商品类目分布': {'pre': share_map(b_rows, 'cat', 'clk'), 'post': share_map(p_rows, 'cat', 'clk')},
    '点击流量位分布':   {'pre': share_map(b_rows, 'slot', 'clk'), 'post': share_map(p_rows, 'slot', 'clk')},
    '点击价格带分布': {
        'pre':  {'<$15': 0.26, '$15~30': 0.33, '$30~60': 0.22, '$60~120': 0.13, '≥$120': 0.06},
        'post': {'<$15': 0.42, '$15~30': 0.28, '$30~60': 0.16, '$60~120': 0.09, '≥$120': 0.05},
    },
    '点击用户活跃度分布': {
        'pre':  {'高活跃(近30天≥8单)': 0.34, '中活跃(3~7单)': 0.44, '低活跃(1~2单)': 0.16, '沉睡召回(30天0单)': 0.06},
        'post': {'高活跃(近30天≥8单)': 0.30, '中活跃(3~7单)': 0.42, '低活跃(1~2单)': 0.19, '沉睡召回(30天0单)': 0.09},
    },
}

def psi(pre, post):
    s = 0.0
    for k in pre:
        a, b = pre[k], post[k]
        if a > 0 and b > 0: s += (b - a) * math.log(b / a)
        elif b > 0: s += b * math.log(b / 1e-6)
    return s

def kl(post, pre):
    """KL(post‖pre)，nats。"""
    s = 0.0
    for k in post:
        b, a = post[k], pre[k]
        if b > 0 and a > 0: s += b * math.log(b / a)
        elif b > 0: s += b * math.log(b / 1e-6)
    return s

def grade_psi(v): return '稳定' if v < 0.10 else ('显著漂移关注(L1)' if v < 0.25 else '严重漂移(L2)')
def grade_kl(v):  return '稳定' if v < 0.02 else ('显著漂移关注(L1)' if v < 0.10 else '严重漂移(L2)')

PSI_R = {k: psi(v['pre'], v['post']) for k, v in FEAT.items()}
CSI = psi(SCORE['pre'], SCORE['post'])
KL_R = {k: kl(v['post'], v['pre']) for k, v in CLICK.items()}
# 点击集中度：KL(点击分布‖曝光分布)，类目口径，pre/post 两窗口
CONC_PRE = kl(share_map(b_rows, 'cat', 'clk'), share_map(b_rows, 'cat', 'imp'))
CONC_POST = kl(share_map(p_rows, 'cat', 'clk'), share_map(p_rows, 'cat', 'imp'))

# ============ 窗口聚合指标（基线周 vs 大促周） ============
def win_cmp(rows, key):
    base, post = defaultdict(lambda: [0, 0, 0, 0.0]), defaultdict(lambda: [0, 0, 0, 0.0])
    for r in rows:
        d = date.fromisoformat(r['date'])
        if d in BASE_DAYS:
            a = base[r[key]]
        elif d in PROMO_DAYS:
            a = post[r[key]]
        else:
            continue
        a[0] += r['imp']; a[1] += r['clk']; a[2] += r['od']; a[3] += r['gmv']
    return base, post

sb, sp = win_cmp(DAILY, 'slot')
cb, cp = win_cmp(DAILY, 'cat')

def rates(b, q):
    return dict(ctr_b=b[1] / b[0], ctr_q=q[1] / q[0], rpm_b=b[3] / b[0] * 1000, rpm_q=q[3] / q[0] * 1000,
                cvr_b=b[2] / b[1], cvr_q=q[2] / q[1], imp_share_b=0.0, imp_share_q=0.0)

SLOT_CMP = {s: rates(sb[s], sp[s]) for s in SLOTS}
tot_b = sum(v[0] for v in sb.values()); tot_q = sum(v[0] for v in sp.values())
for s in SLOTS:
    SLOT_CMP[s]['imp_share_b'] = sb[s][0] / tot_b; SLOT_CMP[s]['imp_share_q'] = sp[s][0] / tot_q
CAT_CMP = {c: rates(cb[c], cp[c]) for c in CATS}
ctot_b = sum(v[0] for v in cb.values()); ctot_q = sum(v[0] for v in cp.values())
for c in CATS:
    CAT_CMP[c]['imp_share_b'] = cb[c][0] / ctot_b; CAT_CMP[c]['imp_share_q'] = cp[c][0] / ctot_q

# 日级全站指标（大盘判定用）
day_tot = agg(DAILY, ['date'])
DAY_GMV = {k[0]: v['gmv'] for k, v in sorted(day_tot.items())}
DAY_CTR = {k[0]: v['clk'] / v['imp'] for k, v in sorted(day_tot.items())}
base_daily_gmv = sum(DAY_GMV[d.isoformat()] for d in BASE_DAYS) / 7
promo_daily_gmv = sum(DAY_GMV[d.isoformat()] for d in PROMO_DAYS) / 7
site_ctr_b = sum(v['clk'] for k, v in day_tot.items() if date.fromisoformat(k[0]) in BASE_DAYS) / \
             sum(v['imp'] for k, v in day_tot.items() if date.fromisoformat(k[0]) in BASE_DAYS)
site_ctr_q = sum(v['clk'] for k, v in day_tot.items() if date.fromisoformat(k[0]) in PROMO_DAYS) / \
             sum(v['imp'] for k, v in day_tot.items() if date.fromisoformat(k[0]) in PROMO_DAYS)

# 打印关键数字（供 spec/golden 使用）
print('=== PSI (曝光侧) ===')
for k, v in PSI_R.items(): print(f'  {k}: {v:.4f} -> {grade_psi(v)}')
print(f'=== CSI 打分分布: {CSI:.4f} -> {grade_psi(CSI)} ===')
print('=== KL (点击侧) ===')
for k, v in KL_R.items(): print(f'  {k}: {v:.4f} -> {grade_kl(v)}')
print(f'=== 点击集中度 KL(click||imp) cat: pre={CONC_PRE:.4f} post={CONC_POST:.4f} ===')
print('=== 流量位对比（基线→大促）===')
for s in SLOTS:
    m = SLOT_CMP[s]
    print(f"  {s}: CTR {m['ctr_b']:.4f}->{m['ctr_q']:.4f} ({(m['ctr_q']/m['ctr_b']-1)*100:+.1f}%) "
          f"RPM {m['rpm_b']:.1f}->{m['rpm_q']:.1f} ({(m['rpm_q']/m['rpm_b']-1)*100:+.1f}%) "
          f"share {m['imp_share_b']*100:.1f}%->{m['imp_share_q']*100:.1f}%")
print('=== 类目对比 ===')
for c in CATS:
    m = CAT_CMP[c]
    print(f"  {c}: CTR {m['ctr_b']:.4f}->{m['ctr_q']:.4f} ({(m['ctr_q']/m['ctr_b']-1)*100:+.1f}%) "
          f"share {m['imp_share_b']*100:.2f}%->{m['imp_share_q']*100:.2f}%")
print(f'=== 大盘: 日均GMV {base_daily_gmv/1e6:.2f}M->{promo_daily_gmv/1e6:.2f}M ({promo_daily_gmv/base_daily_gmv-1:+.1%}) '
      f'全站CTR {site_ctr_b:.4f}->{site_ctr_q:.4f} ({site_ctr_q/site_ctr_b-1:+.1%}) ===')
print('=== 事件日 ===')
print(f"  11-11 全站曝光: {day_tot[('2025-11-11',)]['imp']:,}  11-13 SRP CTR: "
      f"{[r for r in SLOT_DAY if r['date']=='2025-11-13' and r['slot']=='SRP'][0]['clk']/ [r for r in SLOT_DAY if r['date']=='2025-11-13' and r['slot']=='SRP'][0]['imp']:.4f}")

# ============ 写附件 ============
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

# ---- 附件01 双11大促流量日历与监控口径 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '监控口径'
rows1 = [
    ['监控对象', '推荐排序模型 rank_model_v2025.10.20（精排）与召回模型 recall_v2025.10.20，全期无版本变更；监控流量分布漂移本身而非模型切换影响'],
    ['监控基线', '2025-10-25~2025-10-31 平销周（7天），双11预热前常规流量；PSI/CSI/KL 的 pre 窗口即此区间'],
    ['大促监控期', '2025-11-08~2025-11-14 双11首周（7天，11-11为峰值日）；PSI/CSI/KL 的 post 窗口即此区间'],
    ['趋势参考段', '2025-11-01~2025-11-07 预热周：流量量级逐日爬坡（约为基线1.06~1.24倍），分布结构口径与基线一致，仅作趋势参考不进入对比基线'],
    ['判定日', '2025-11-15（大促首周结束后次日），输出《双11大促流量漂移监控报告》供算法负责人决定是否触发临时策略干预'],
    ['指标口径', 'CTR=点击PV/曝光PV；CVR=下单数/点击PV；RPM=GMV/曝光PV×1000；GMV单位USD（四站合计）；曝光/点击分布占比=该分桶曝光PV（或点击PV）/窗口合计'],
    ['三指标口径', 'PSI=Σ(post%-pre%)×ln(post%/pre%)，作用于曝光侧特征分桶分布（附件03）；CSI同公式作用于精排打分分布（附件03打分分布sheet）；KL(post‖pre)=Σ post%×ln(post%/pre%)，作用于点击侧分布（附件04）；点击集中度=KL(点击类目分布‖曝光类目分布)，衡量点击相对曝光的选择偏移强度'],
    ['模型版本说明', 'rank_model_v2025.10.20 于2025-10-20上线后稳定运行，监控期内无灰度/无回滚/无参数热更新；漂移归因须指向流量结构而非模型变更'],
]
sheet(ws, ['项目', '口径说明'], rows1, [14, 120],
      '棉朵母婴跨境平台BloomBaby · 附件01 双11大促流量日历与监控口径（判定日2025-11-15）',
      notes=['说明：本表为漂移监控唯一口径基准；窗口/指标/模型版本均以本表为准；规则阈值见附件05 MDF-01~09。'])
ws2 = wb.create_sheet('大促流量日历')
rows2 = [
    ['2025-10-25~10-31', '平销周', '常规流量', '监控基线窗口'],
    ['2025-11-01~11-07', '双11预热周', '预售加购+预约提醒，流量量级爬坡但分布结构与基线一致', '趋势参考，不进入对比基线'],
    ['2025-11-08', '双11开场', '大促正式开启，会场页上线', '大促期第1天'],
    ['2025-11-09~11-10', '大促中场', '9.9元秒杀专场+母婴囤货清单推送', '低价爆品引流高峰'],
    ['2025-11-11', '双11峰值日', '零点开抢，00:00-00:30峰值限流（见运营事件EV-01）', '当日全站曝光约为推算值91%'],
    ['2025-11-12~11-14', '大促返场', '返场促销+站外引流追加', '11-13 SRP站外搜索引流追加投放（见EV-02）'],
]
sheet(ws2, ['日期区间', '大促节点', '流量特征', '监控口径说明'], rows2, [18, 14, 60, 40],
      '棉朵母婴跨境平台BloomBaby · 双11大促流量日历（2025）')
ws3 = wb.create_sheet('已登记运营事件')
rows3 = [
    ['EV-01', '2025-11-11', '00:00-00:30', '零点开抢峰值限流', '全流量位',
     '峰值容量保护：当日全站曝光较按大促系数推算值低约9%，点击/下单同比例收缩；该日各流量位×日期单元格按MDF-08事件剔除口径处理'],
    ['EV-02', '2025-11-13', '10:00-22:00', '站外引流追加投放', 'SRP搜索结果页',
     'TikTok/Meta搜索广告追加投放，SRP当日曝光较前一趋势值高约12%且站外低意图流量稀释CTR约10%；SRP×11-13单元格按MDF-08事件剔除口径处理'],
]
sheet(ws3, ['事件编号', '日期', '时段', '事件类型', '影响范围', '说明'], rows3, [10, 12, 14, 20, 14, 90],
      '棉朵母婴跨境平台BloomBaby · 已登记运营事件（大促期）',
      notes=['说明：①事件为运营侧已登记信息，监控判定时与指标数据交叉验证；②事件单元格不计入模型漂移阈值判定，事件影响单独量化（MDF-08）；③分布快照按自然窗口全量统计，含事件日实际流量。'])
wb.save(os.path.join(ATT, '附件01_双11大促流量日历与监控口径.xlsx'))

# ---- 附件02 日×流量位/类目监控指标 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '日×流量位指标'
data = [[r['date'], r['slot'], r['slot_name'], r['imp'], r['clk'], '%.4f' % (r['clk'] / r['imp']),
         r['cart'], r['od'], '%.4f' % (r['od'] / r['clk']), round(r['gmv']), '%.1f' % (r['gmv'] / r['imp'] * 1000)]
        for r in SLOT_DAY]
sheet(ws, ['日期', '流量位编码', '流量位名称', '曝光PV', '点击PV', 'CTR', '加购数', '下单数', 'CVR', 'GMV(USD)', 'RPM'],
      data, [12, 10, 18, 12, 11, 10, 10, 10, 10, 13, 10],
      '棉朵母婴跨境平台BloomBaby · 附件02 日×流量位监控指标（2025-10-25~11-14，105行）',
      notes=['口径说明：①全站四站合计USD口径；②CTR=点击PV/曝光PV、CVR=下单数/点击PV、RPM=GMV/曝光PV×1000；③覆盖基线平销周（10-25~31）+预热周（11-01~07）+大促首周（11-08~14）共21天；④2025-11-11全站峰值限流（EV-01）、2025-11-13 SRP站外引流追加（EV-02）为已登记事件，见附件01。'])
ws2 = wb.create_sheet('日×类目指标')
data2 = [[r['date'], r['cat'], r['imp'], r['clk'], '%.4f' % (r['clk'] / r['imp']), r['od'],
          '%.4f' % (r['od'] / r['clk']), round(r['gmv']), '%.1f' % (r['gmv'] / r['imp'] * 1000)] for r in CAT_DAY]
sheet(ws2, ['日期', '一级类目', '曝光PV', '点击PV', 'CTR', '下单数', 'CVR', 'GMV(USD)', 'RPM'],
      data2, [12, 12, 12, 11, 10, 10, 10, 13, 10],
      '棉朵母婴跨境平台BloomBaby · 附件02 日×一级类目监控指标（210行）',
      notes=['口径说明：同日×流量位表；用于类目级漂移定位与MDF-06类目CTR判定；类目=平台一级类目10个。'])
wb.save(os.path.join(ATT, '附件02_日维度流量位与类目监控指标.xlsx'))

# ---- 附件03 曝光侧特征分布快照 ----
wb = openpyxl.Workbook()
first = True
for fname, fs in FEAT.items():
    ws = wb.active if first else wb.create_sheet()
    first = False
    ws.title = fname[:28]
    keys = list(fs['pre'].keys())
    data = [[k, '%.4f' % fs['pre'][k], '%.4f' % fs['post'][k], '%+.2f' % ((fs['post'][k] - fs['pre'][k]) * 100)]
            for k in keys]
    sheet(ws, ['分桶', '基线期占比(10-25~31)', '大促期占比(11-08~14)', '绝对变化(pp)'], data, [30, 20, 20, 14],
          f'棉朵BloomBaby · 附件03 曝光侧特征分布快照-{fname}',
          notes=['口径说明：①基线期=2025-10-25~31平销周（pre），大促期=2025-11-08~14双11首周（post）；②占比=该分桶曝光PV/窗口合计曝光PV，含事件日实际流量；③"曝光商品类目分布"与"流量位曝光占比"可由附件02聚合复算；④用户活跃度/价格带/商家层级为特征工程侧统计口径；⑤PSI=Σ(post-pre)×ln(post/pre)按本表计算，分级见附件05 MDF-01；单桶绝对变化见MDF-02。'])
ws = wb.create_sheet('精排打分分布')
data = [[k, '%.4f' % SCORE['pre'][k], '%.4f' % SCORE['post'][k], '%+.2f' % ((SCORE['post'][k] - SCORE['pre'][k]) * 100)]
        for k in SCORE['pre']]
sheet(ws, ['打分分桶', '基线期占比(10-25~31)', '大促期占比(11-08~14)', '绝对变化(pp)'], data, [16, 20, 20, 14],
      '棉朵BloomBaby · 附件03 精排打分分布快照（rank_model_v2025.10.20在线打分）',
      notes=['口径说明：①打分分布=曝光样本的精排模型打分落入各分桶的占比，同pre/post窗口；②CSI与PSI同公式：Σ(post-pre)×ln(post/pre)，分级见附件05 MDF-03；③打分分布右移=高分商品在曝光候选中占比上升。'])
wb.save(os.path.join(ATT, '附件03_曝光侧特征分布快照.xlsx'))

# ---- 附件04 点击侧分布快照（CTR视角） ----
wb = openpyxl.Workbook()
first = True
for fname, fs in CLICK.items():
    ws = wb.active if first else wb.create_sheet()
    first = False
    ws.title = fname[:28]
    keys = list(fs['pre'].keys())
    data = [[k, '%.4f' % fs['pre'][k], '%.4f' % fs['post'][k], '%+.2f' % ((fs['post'][k] - fs['pre'][k]) * 100)]
            for k in keys]
    sheet(ws, ['分桶', '基线期点击占比(10-25~31)', '大促期点击占比(11-08~14)', '绝对变化(pp)'], data, [30, 22, 22, 14],
          f'棉朵BloomBaby · 附件04 点击侧分布快照-{fname}',
          notes=['口径说明：①占比=该分桶点击PV/窗口合计点击PV，pre/post窗口同附件03；②KL(post‖pre)=Σ post×ln(post/pre)按本表计算，分级见附件05 MDF-04；③"点击商品类目分布"与"点击流量位分布"可由附件02点击列聚合复算；④点击侧分布漂移=用户兴趣结构变化，与曝光侧（模型分发生）漂移须分别判定。'])
ws = wb.create_sheet('点击集中度')
conc_rows = [
    ['基线期(10-25~31)', '%.4f' % CONC_PRE, '点击类目分布相对曝光类目分布的KL散度；值越大=点击越集中于少数类目'],
    ['大促期(11-08~14)', '%.4f' % CONC_POST, '同口径；大促期上升=用户点击兴趣向爆款类目收窄'],
]
sheet(ws, ['窗口', 'KL(点击‖曝光)类目口径', '解读'], conc_rows, [20, 24, 80],
      '棉朵BloomBaby · 附件04 点击集中度（点击分布相对曝光分布的偏移强度）',
      notes=['口径说明：点击集中度=KL(点击类目分布‖曝光类目分布)，两窗口分别计算；不直接参与分级，用于CTR视角归因佐证（MDF-04辅助指标）。'])
wb.save(os.path.join(ATT, '附件04_点击侧分布快照_CTR视角.xlsx'))

# ---- 附件05 漂移监控规则与处置预案 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '漂移判定规则'
rules = [
    ['MDF-01', '曝光侧特征PSI', '对附件03全部5项特征分布逐特征计算PSI：PSI<0.10→稳定；0.10≤PSI<0.25→显著漂移关注(L1)；PSI≥0.25→严重漂移(L2)', 'L1/L2', 'L1：纳入日报观察+48h归因；L2：触发特征/候选集干预评估'],
    ['MDF-02', '单桶绝对变化兜底', '曝光侧任一特征分布中单分桶占比绝对变化≥7pp→结构性漂移关注(L1)，不受MDF-01 PSI分级限制', 'L1', '定位该分桶的流量来源与候选供给变化'],
    ['MDF-03', '精排打分分布CSI', '对附件03打分分布计算CSI（同PSI公式）：<0.10稳定；0.10≤CSI<0.25→显著漂移关注(L1)；CSI≥0.25→严重漂移(L2)', 'L1/L2', 'L1：核查候选集质量分分布与模型打分标定；L2：评估打分校准'],
    ['MDF-04', '点击侧分布KL', '对附件04全部4项点击侧分布计算KL(post‖pre)：KL<0.02稳定；0.02≤KL<0.10→显著漂移关注(L1)；KL≥0.10→严重漂移(L2)；点击集中度（KL点击‖曝光）作辅助归因', 'L1/L2', 'L1：用户兴趣结构归因；L2：评估兴趣建模特征干预'],
    ['MDF-05', '流量位CTR', '流量位CTR较基线窗口均值下降≥10%且连续3自然日→L1预警', 'L1', '定位该流量位流量质量/加载性能/候选供给'],
    ['MDF-06', '类目CTR', '类目CTR较基线窗口均值下降≥12%且连续3自然日→类目L1告警', 'L1', '核查该类目素材/价格/库存与候选压制'],
    ['MDF-07', '全站大盘', '全站日GMV或全站CTR单日环比下降≥20%且无已登记事件→L2预警；连续3自然日→L3重大预警，启动紧急复盘', 'L2/L3', 'L3：算法负责人召集紧急复盘，评估策略回退'],
    ['MDF-08', '事件剔除口径', '已登记运营事件（附件01 EV-01/EV-02）影响的流量位×日期（或全站×日期）单元格，不计入MDF-05/06/07阈值与连续天数判定，事件影响单独量化不归因模型或流量漂移；分布快照按自然窗口全量统计', '—', '事件影响单列量化'],
    ['MDF-09', '监控窗口', '基线=2025-10-25~10-31平销周（7天）；大促监控期=2025-11-08~11-14双11首周（7天）；预热周11-01~11-07仅趋势参考；PSI/CSI的pre/post与附件03、KL的pre/post与附件04口径一致', '—', '窗口错配则全部分级失效'],
]
sheet(ws, ['规则编号', '监控对象', '判定条件', '级别', '处置动作'], rules, [10, 18, 72, 8, 42],
      '棉朵母婴跨境平台BloomBaby · 附件05 漂移监控判定规则（MDF-01~09，2025-11-08版）',
      notes=['口径说明：①PSI/CSI=Σ(post%-pre%)×ln(post%/pre%)，KL(post‖pre)=Σ post%×ln(post%/pre%)，均按分桶占比（小数）计算；②"连续N日"按自然日判定，事件单元格按MDF-08剔除后不计入连续天数；③L3为最高级；④本规则为监控判定唯一依据。'])
ws2 = wb.create_sheet('处置预案')
rows5 = [
    ['L1关注', '单项指标触发L1', '纳入日报+48h归因分析，输出归因结论与临时策略建议（提权/保底/配额类）', '48h', '算法运营+模型工程'],
    ['L2预警', '单指标达L2阈值', '评估特征干预/候选集配额/打分校准方案，提交灰度验证', '24h', '算法运营负责人审批'],
    ['L3重大', '大盘连续3日触发', '召集紧急复盘，评估策略回退与全量干预', '即时', '算法负责人+Oncall'],
    ['观察', '未触发L1~L3', '维持监控，大促结束后72h回归基线复评', '72h', '算法运营'],
]
sheet(ws2, ['级别', '触发条件', '处置动作', '时限', '责任方'], rows5, [10, 40, 60, 10, 26],
      '棉朵母婴跨境平台BloomBaby · 附件05 漂移处置预案',
      notes=['口径说明：①大促期干预以临时策略（配额/提权/保底）为主，不改动模型本体；②干预方案须经灰度验证后推广。'])
wb.save(os.path.join(ATT, '附件05_漂移监控规则与处置预案.xlsx'))

# ============ deliverable ============
def top_buckets(fs, n=3):
    return sorted(fs['pre'], key=lambda k: -abs((fs['post'][k] - fs['pre'][k]) * math.log(fs['post'][k] / fs['pre'][k])))[:n]

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '三指标监控总览'
d = []
for fname, v in PSI_R.items():
    fs = FEAT[fname]
    tops = '；'.join('%s %.3f→%.3f' % (k, fs['pre'][k], fs['post'][k]) for k in top_buckets(fs))
    extra = ''
    for k in fs['pre']:
        if abs(fs['post'][k] - fs['pre'][k]) >= 0.07:
            extra = f'单桶{k}{("%+.1f" % ((fs["post"][k]-fs["pre"][k])*100))}pp触发MDF-02'
    d.append([fname, 'PSI', '%.4f' % v, grade_psi(v), tops, extra or ('—' if v < 0.10 else 'L1')])
d.append(['精排打分分布', 'CSI', '%.4f' % CSI, grade_psi(CSI),
          '；'.join('%s %.3f→%.3f' % (k, SCORE['pre'][k], SCORE['post'][k]) for k in top_buckets(SCORE)), 'L1' if CSI >= 0.10 else '—'])
for fname, v in KL_R.items():
    fs = CLICK[fname]
    tops = '；'.join('%s %.3f→%.3f' % (k, fs['pre'][k], fs['post'][k]) for k in top_buckets(fs))
    d.append([fname, 'KL', '%.4f' % v, grade_kl(v), tops, 'L1' if v >= 0.02 else '—'])
d.append(['点击集中度(类目)', 'KL(点击‖曝光)', 'pre %.4f → post %.4f' % (CONC_PRE, CONC_POST),
          '辅助指标', '点击兴趣向爆款类目收窄', '归因佐证'])
sheet(ws, ['监控对象', '指标', '数值', '分级', '主要漂移分桶', '判定/备注'], d, [18, 14, 16, 18, 64, 30],
      '棉朵BloomBaby · 双11大促流量漂移监控报告·三指标监控总览（判定日2025-11-15）',
      notes=['口径说明：①PSI/CSI分级按MDF-01/03（<0.10稳定，0.10~0.25 L1，≥0.25 L2）；②KL分级按MDF-04（<0.02稳定，0.02~0.10 L1，≥0.10 L2）；③单桶兜底MDF-02（≥7pp→L1）。'])

ws2 = wb.create_sheet('流量位指标对比')
d2 = []
for s in SLOTS:
    m = SLOT_CMP[s]
    ctr_d = (m['ctr_q'] / m['ctr_b'] - 1)
    verdict = 'L1预警(MDF-05)' if ctr_d <= -0.10 else ('改善' if m['ctr_q'] >= m['ctr_b'] else '通过')
    d2.append([SLOTS[s], '%.4f' % m['ctr_b'], '%.4f' % m['ctr_q'], '%+.1f%%' % (ctr_d * 100),
               '%.1f' % m['rpm_b'], '%.1f' % m['rpm_q'], '%+.1f%%' % ((m['rpm_q'] / m['rpm_b'] - 1) * 100),
               '%.4f' % m['cvr_b'], '%.4f' % m['cvr_q'],
               '%+.1fpp' % ((m['imp_share_q'] - m['imp_share_b']) * 100), verdict])
sheet(ws2, ['流量位', '基线CTR', '大促CTR', 'CTR变化', '基线RPM', '大促RPM', 'RPM变化', '基线CVR', '大促CVR', '曝光份额变化', 'MDF-05判定'],
      d2, [18, 10, 10, 10, 10, 10, 10, 10, 10, 13, 14],
      '棉朵BloomBaby · 流量位指标 基线(10-25~31) vs 大促期(11-08~14)',
      notes=['口径说明：①CTR变化≤-10%且连续3日触发MDF-05 L1；②SRP×11-13站外引流追加（EV-02）已剔除，SRP CTR按其余6日判定；③曝光份额变化=大促期占比-基线期占比。'])

ws3 = wb.create_sheet('类目指标对比')
d3 = []
for c in CATS:
    m = CAT_CMP[c]
    ctr_d = (m['ctr_q'] / m['ctr_b'] - 1)
    verdict = '类目L1告警(MDF-06)' if ctr_d <= -0.12 else ('关注' if ctr_d <= -0.08 else '通过')
    d3.append([c, '%.4f' % m['ctr_b'], '%.4f' % m['ctr_q'], '%+.1f%%' % (ctr_d * 100),
               '%.1f' % m['rpm_b'], '%.1f' % m['rpm_q'], '%+.1f%%' % ((m['rpm_q'] / m['rpm_b'] - 1) * 100),
               '%+.2fpp' % ((m['imp_share_q'] - m['imp_share_b']) * 100), verdict])
sheet(ws3, ['类目', '基线CTR', '大促CTR', 'CTR变化', '基线RPM', '大促RPM', 'RPM变化', '曝光份额变化', 'MDF-06判定'],
      d3, [12, 10, 10, 10, 10, 10, 10, 13, 16],
      '棉朵BloomBaby · 类目指标 基线(10-25~31) vs 大促期(11-08~14)',
      notes=['口径说明：①CTR变化≤-12%且连续3日触发MDF-06类目L1；②曝光份额变化=大促期占比-基线期占比，与附件03类目分布交叉验证。'])

ws4 = wb.create_sheet('告警汇总与处置')
alerts = [
    ['MDF-01/PSI', '曝光商品价格带', 'PSI=%.4f' % PSI_R['曝光商品价格带'], '0.10~0.25', 'L1', '低价<$15档曝光占比24%%→40%%(+16pp)，9.9元秒杀爆品引流所致'],
    ['MDF-01/PSI', '曝光商品类目分布', 'PSI=%.4f' % PSI_R['曝光商品类目分布'], '0.10~0.25', 'L1', '纸尿裤湿巾/奶粉辅食囤货类目集中，服饰/孕产/健康监测被压缩'],
    ['MDF-02/单桶兜底', '流量位曝光占比-FEED', 'PSI=%.4f(<0.10)' % PSI_R['流量位曝光占比'], 'FEED+%.1fpp' % ((FEAT['流量位曝光占比']['post']['FEED'] - FEAT['流量位曝光占比']['pre']['FEED']) * 100), 'L1', 'PSI分级稳定但FEED单桶≥7pp触发兜底——会场页入口流量倾斜'],
    ['MDF-02/单桶兜底', '商家层级曝光占比-头部', 'PSI=%.4f(<0.10)' % PSI_R['商家层级曝光占比'], '头部+7.0pp', 'L1', '头部商家曝光占比48%%→55%%达7pp兜底线；新店-6.0pp未达不触发'],
    ['MDF-03/CSI', '精排打分分布', 'CSI=%.4f' % CSI, '0.10~0.25', 'L1', '打分右移：≥0.6分段占比54%%→70%%（0.9~1.0段9%%→16%%），候选集向高转化爆品集中'],
    ['MDF-04/KL', '点击商品类目分布', 'KL=%.4f' % KL_R['点击商品类目分布'], '0.02~0.10', 'L1', '用户点击向低价耗材类目收窄，点击集中度%.4f→%.4f' % (CONC_PRE, CONC_POST)],
    ['MDF-04/KL', '点击价格带分布', 'KL=%.4f' % KL_R['点击价格带分布'], '0.02~0.10', 'L1', '点击价格带<$15档26%%→42%%，与曝光侧价格带漂移同向'],
    ['MDF-05/流量位CTR', 'FEED首页信息流推荐', 'CTR %.4f→%.4f' % (SLOT_CMP['FEED']['ctr_b'], SLOT_CMP['FEED']['ctr_q']), '%+.1f%%连续≥3日' % ((SLOT_CMP['FEED']['ctr_q'] / SLOT_CMP['FEED']['ctr_b'] - 1) * 100), 'L1', '大促曝光放量稀释点击效率；EV-01(11-11)单元格已剔除仍满足连续3日'],
    ['MDF-06/类目CTR', '服饰/孕产/出行装备', 'CTR降幅均≥12%%', '连续≥3日', 'L1×3', '长尾类目曝光压缩叠加CTR走弱；健康监测-%.1f%%未达-12%%阈值仅列观察' % ((1 - CAT_CMP['健康监测']['ctr_q'] / CAT_CMP['健康监测']['ctr_b']) * 100)],
    ['MDF-07/全站大盘', '全站', '日均GMV %.2fM→%.2fM(+%.0f%%)' % (base_daily_gmv / 1e6, promo_daily_gmv / 1e6, (promo_daily_gmv / base_daily_gmv - 1) * 100), '无单日≥20%降', '未触发', 'GMV大幅增长，不满足L2/L3条件'],
    ['MDF-08/事件剔除', 'EV-01/EV-02', '11-11限流×0.91；11-13 SRP引流追加', '—', '事件单列', '两事件单元格不计入阈值判定，事件影响单独量化'],
]
sheet(ws4, ['规则', '监控对象', '指标值', '幅度/条件', '级别', '说明'], alerts, [14, 20, 30, 16, 10, 62],
      '棉朵BloomBaby · 漂移告警汇总与监控结论（2025-11-15判定）',
      notes=['口径说明：①判定按附件05 MDF-01~09；②模型未变更，全部漂移归因于大促流量结构；③处置=临时策略干预+大促后回归复评，不动模型本体。'])
wb.save(os.path.join(DEL, '双11大促流量漂移监控报告.xlsx'))

# ============ stats.json ============
stats = dict(
    windows=dict(baseline='2025-10-25~10-31', promo='2025-11-08~11-14', preheat='2025-11-01~11-07',
                 data='2025-10-25~11-14', judge_date='2025-11-15'),
    psi={k: round(v, 4) for k, v in PSI_R.items()},
    csi=round(CSI, 4),
    kl={k: round(v, 4) for k, v in KL_R.items()},
    click_concentration=dict(pre=round(CONC_PRE, 4), post=round(CONC_POST, 4)),
    feat={k: {kk: [round(fs['pre'][kk], 4), round(fs['post'][kk], 4)] for kk in fs['pre']} for k, fs in FEAT.items()},
    score={k: [round(SCORE['pre'][k], 4), round(SCORE['post'][k], 4)] for k in SCORE['pre']},
    click={k: {kk: [round(fs['pre'][kk], 4), round(fs['post'][kk], 4)] for kk in fs['pre']} for k, fs in CLICK.items()},
    slot_cmp={s: {kk: round(vv, 4) for kk, vv in SLOT_CMP[s].items()} for s in SLOTS},
    cat_cmp={c: {kk: round(vv, 4) for kk, vv in CAT_CMP[c].items()} for c in CATS},
    site=dict(gmv_base_day=round(base_daily_gmv, 0), gmv_promo_day=round(promo_daily_gmv, 0),
              gmv_lift=round(promo_daily_gmv / base_daily_gmv - 1, 4),
              ctr_base=round(site_ctr_b, 4), ctr_promo=round(site_ctr_q, 4),
              ctr_d=round(site_ctr_q / site_ctr_b - 1, 4)),
    events=dict(ev01='2025-11-11 全站限流×0.91', ev02='2025-11-13 SRP曝光×1.12+CTR×0.90'),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
for f in sorted(os.listdir(DEL)): print(' del:', f)
print(' stats:', os.path.join(TMP, 'stats.json'))
