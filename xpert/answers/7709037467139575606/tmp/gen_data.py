#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 黑五周分时段推荐流量分布与转化漏斗分析 任务数据生成器
任务：7709037467139575606 推荐搜索算法运营工作流 > 分析推荐流量分布（wave07 T4）
场景：独立站(Shopify)+App 黑五大促周 2025-11-28~12-02（美东时间ET），
      三入口（首页猜你喜欢/搜索结果页推荐/详情页关联推荐）×24小时分时段流量结构与漏斗复盘，
      基准周=2025-11-21~11-25（大促前一周同口径），复盘输出供双12流量策略调整
与参考题差异：参考题7705056842687287080为月度渠道×SKU分布（5渠道汇总+24SKU榜）；
      本题为大促分时段结构（3入口×24h×5天=360行明细），时段分层/峰谷窗口/
      开闸突增/黄金低效/凌晨稀释为专属判定，运营事件附件供异常归因交叉验证
生成：
  attachments/附件01_黑五周分时段推荐流量明细.xlsx（360行=5天×3入口×24h）
  attachments/附件02_分时段流量分析口径与规则.xlsx（TF-01~05）
  attachments/附件03_流量入口与时段分层定义.xlsx（3入口+6时段层+24h映射+大促日历）
  attachments/附件04_基准周汇总与大促目标.xlsx（基准分入口×层汇总+6项目标）
  attachments/附件05_大促运营事件与策略变更记录.xlsx（7条事件）
  deliverables/黑五周分时段推荐流量分布与转化漏斗分析报告.xlsx（5表）
  tmp/stats.json
判定口径（附件02权威）：
  TF-01 指标：CTR=点击/曝光；加购率=加购/点击；CVR=订单/点击；AOV=GMV/订单；
        占比分母：入口占比=入口曝光/周合计；层占比=当日三入口层曝光/当日总曝光
  TF-02 时段层(ET)：T1凌晨0-5/T2早间6-8/T3日间9-16/T4傍晚17-19/T5黄金20-22/T6深夜23
  TF-03 基准：基准周=11-21~11-25同口径；环比=(促期-基准)/基准；层占比差=促期-基准(pp)
  TF-04 异常：A入口曝光占比带(首页40-50%/搜索20-30%/详情页25-35%，周合计)；
        B单小时突增>当日该入口24h均值×2.5；C T5层CVR<当日该入口CVR×0.9；
        D T1层曝光占比>10%且T1层CTR<当日全站CTR×0.75；E层曝光占比vs基准|Δ|>6pp；
        F入口日曝光较基准日均倍率<1.2或>3.0
  TF-05 目标：G1周日均曝光≥基准日均×1.6；G2周GMV≥$110,000；G3 T5层GMV占比≥22%；
        G4搜索GMV占比≥18%；G5 T1层订单占比≤8%；G6三入口CVR均≥6.5%
"""
import json, os, sys

_HERE = os.path.dirname(os.path.abspath(__file__))
_PKG = os.path.dirname(_HERE)                       # answers/<tid>
_BASE = os.path.dirname(os.path.dirname(_PKG))      # 仓根
sys.path.insert(0, os.path.join(_BASE, "tmp", "package_template"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

ATT = os.path.join(_PKG, "attachments")
DEL = os.path.join(_PKG, "deliverables")
TMP = _HERE

# ============ 常量定义 ============
ENTRIES = ['首页猜你喜欢', '搜索结果页推荐', '详情页关联推荐']
E_HOME, E_SRCH, E_PDP = ENTRIES
DAYS = ['2025-11-28', '2025-11-29', '2025-11-30', '2025-12-01', '2025-12-02']
DAY_TAG = {'2025-11-28': '黑五(开闸日)', '2025-11-29': '大促周六', '2025-11-30': '大促周日',
           '2025-12-01': '网一(Cyber Monday)', '2025-12-02': '收尾日'}
# 时段层：hour -> 层
LAYERS = [('T1凌晨', 0, 5), ('T2早间', 6, 8), ('T3日间', 9, 16),
          ('T4傍晚', 17, 19), ('T5黄金', 20, 22), ('T6深夜', 23, 23)]
H2L = {}
for ln, lo, hi in LAYERS:
    for h in range(lo, hi + 1):
        H2L[h] = ln
LAYER_HOURS = {ln: f'{lo:02d}:00-{hi+1:02d}:00' if hi < 23 else '23:00-24:00' for ln, lo, hi in LAYERS}
LAYER_HOURS['T1凌晨'] = '00:00-06:00'

# 基准（附件04给定，正常周聚合口径）
BASE_DAILY = {E_HOME: 60000, E_SRCH: 30000, E_PDP: 40000}          # 曝光/日
BASE_WEEK = {E_HOME: 300000, E_SRCH: 150000, E_PDP: 200000}        # 曝光/周
BASE_CLICK = {E_HOME: 15000, E_SRCH: 7950, E_PDP: 9400}
BASE_ADD = {E_HOME: 2250, E_SRCH: 1272, E_PDP: 1410}
BASE_ORDER = {E_HOME: 1110, E_SRCH: 675, E_PDP: 667}
BASE_GMV = {E_HOME: 38850, E_SRCH: 15525, E_PDP: 20677}            # =订单×AOV
BASE_LAYER_SHARE = {'T1凌晨': 8.0, 'T2早间': 8.0, 'T3日间': 34.0,
                    'T4傍晚': 15.0, 'T5黄金': 27.0, 'T6深夜': 8.0}  # 正常周层占比(%)
AOV = {E_HOME: 35, E_SRCH: 23, E_PDP: 31}

# 大促周日曝光总量（相对基准日均的倍率在注释）
DAY_TOTAL = {
 '2025-11-28': {E_HOME: 156000, E_SRCH: 60000, E_PDP: 76000},   # ×2.6/×2.0/×1.9
 '2025-11-29': {E_HOME: 93000, E_SRCH: 45000, E_PDP: 58000},    # ×1.55/×1.5/×1.45
 '2025-11-30': {E_HOME: 90000, E_SRCH: 42600, E_PDP: 56000},    # ×1.5/×1.42/×1.4
 '2025-12-01': {E_HOME: 129000, E_SRCH: 55500, E_PDP: 62000},   # ×2.15/×1.85/×1.55(实验前)
 '2025-12-02': {E_HOME: 78000, E_SRCH: 39000, E_PDP: 48000},    # ×1.3/×1.3/×1.2
}
# 24h 相对权重（不必归一；代码内按最大余数法分摊到日总量）
W_BF_HOME = [18, 6, 2.8, 1.2, 0.8, 0.8, 1.2, 2.0, 3.0, 4.5, 5.5, 6.0,
             6.5, 6.0, 5.5, 5.0, 4.5, 4.0, 4.5, 5.0, 5.5, 6.0, 5.0, 3.0]      # 开闸首页0点尖峰
W_BF_SRCH = [7, 3.5, 2.0, 1.2, 0.8, 0.8, 1.2, 2.0, 3.2, 4.8, 6.0, 6.5,
             7.0, 6.5, 6.0, 5.5, 5.0, 4.2, 4.8, 5.2, 5.8, 6.2, 5.2, 3.2]
W_BF_PDP = [8, 4, 2.2, 1.2, 0.8, 0.8, 1.2, 2.0, 3.0, 4.5, 5.5, 6.2,
            6.8, 6.2, 5.5, 5.0, 4.6, 4.2, 4.6, 5.0, 5.6, 6.0, 5.0, 3.0]
W_WKD = [2.0, 1.2, 0.8, 0.5, 0.4, 0.5, 0.8, 1.5, 2.5, 4.0, 5.5, 6.5,
         7.0, 7.0, 6.5, 6.0, 5.5, 5.0, 5.5, 6.0, 7.0, 7.5, 6.0, 4.8]          # 周末：日间高、晚峰回落
W_CM = [3.0, 1.8, 1.0, 0.6, 0.5, 0.6, 1.0, 2.2, 3.3, 4.5, 6.0, 6.5,
        6.5, 6.0, 5.5, 5.0, 4.5, 4.5, 5.0, 5.5, 7.5, 8.0, 6.5, 4.5]          # 网一：晚峰最强
W_TAIL = [1.5, 1.0, 0.7, 0.5, 0.4, 0.5, 0.8, 1.6, 2.6, 4.0, 5.5, 6.5,
          7.4, 7.4, 6.9, 6.4, 5.9, 5.0, 5.5, 6.0, 6.5, 7.0, 5.8, 3.4]         # 收尾日
DAY_W = {
 ('2025-11-28', E_HOME): W_BF_HOME, ('2025-11-28', E_SRCH): W_BF_SRCH, ('2025-11-28', E_PDP): W_BF_PDP,
 ('2025-11-29', E_HOME): W_WKD, ('2025-11-29', E_SRCH): W_WKD, ('2025-11-29', E_PDP): W_WKD,
 ('2025-11-30', E_HOME): W_WKD, ('2025-11-30', E_SRCH): W_WKD, ('2025-11-30', E_PDP): W_WKD,
 ('2025-12-01', E_HOME): W_CM, ('2025-12-01', E_SRCH): W_CM,
 ('2025-12-02', E_HOME): W_TAIL, ('2025-12-02', E_SRCH): W_TAIL, ('2025-12-02', E_PDP): W_TAIL,
}
# 12-01 详情页：AB实验切流 14:00-16:00 曝光回收（附件05 E-04），小时权重×0.4
W_CM_PDP = list(W_CM)
for h in (14, 15, 16):
    W_CM_PDP[h] = round(W_CM_PDP[h] * 0.4, 2)
DAY_W[('2025-12-01', E_PDP)] = W_CM_PDP

# 比率表：入口×时段层 -> (CTR%, 加购率%, CVR%)
RATES = {
 E_HOME: {'T1凌晨': (3.2, 12.0, 5.0), 'T2早间': (4.8, 14.0, 7.0), 'T3日间': (5.0, 15.0, 7.2),
          'T4傍晚': (5.4, 15.5, 7.0), 'T5黄金': (5.8, 15.0, 6.2), 'T6深夜': (4.6, 14.0, 6.8)},
 E_SRCH: {'T1凌晨': (4.0, 14.0, 7.2), 'T2早间': (5.2, 16.0, 8.4), 'T3日间': (5.4, 16.5, 8.6),
          'T4傍晚': (5.5, 16.0, 8.8), 'T5黄金': (5.7, 16.0, 9.0), 'T6深夜': (5.0, 15.0, 8.2)},
 E_PDP: {'T1凌晨': (3.8, 13.0, 5.8), 'T2早间': (4.6, 15.0, 6.8), 'T3日间': (4.8, 15.5, 7.2),
         'T4傍晚': (5.0, 15.5, 7.4), 'T5黄金': (5.2, 15.0, 7.8), 'T6深夜': (4.4, 14.0, 7.0)},
}

# ============ 明细生成 ============
def alloc(total, weights):
    """最大余数法：把 total 按 weights 分摊为整数序列，和=total"""
    s = sum(weights)
    raw = [total * w / s for w in weights]
    base = [int(x) for x in raw]
    rem = total - sum(base)
    order = sorted(range(len(raw)), key=lambda i: raw[i] - base[i], reverse=True)
    for i in order[:rem]:
        base[i] += 1
    return base


# 12-01 详情页实验切流后实际日总量 = 计划量 × 切流后权重和/原权重和
PDP_CM_ACTUAL = round(DAY_TOTAL['2025-12-01'][E_PDP] * sum(W_CM_PDP) / sum(W_CM))

ROWS = []   # (日期, 入口, 小时, 层, 曝光, 点击, 加购, 订单, GMV)
for d in DAYS:
    for e in ENTRIES:
        day_total = PDP_CM_ACTUAL if (d == '2025-12-01' and e == E_PDP) else DAY_TOTAL[d][e]
        exp_h = alloc(day_total, DAY_W[(d, e)])
        for h in range(24):
            ln = H2L[h]
            ctr, adr, cvr = RATES[e][ln]
            imp = exp_h[h]
            clk = round(imp * ctr / 100)
            add = round(clk * adr / 100)
            od = round(clk * cvr / 100)
            gmv = od * AOV[e]
            ROWS.append((d, e, h, ln, imp, clk, add, od, gmv))
assert len(ROWS) == 360

# ============ 聚合 ============
def agg(rows):
    """rows -> dict(曝光,点击,加购,订单,GMV,CTR,加购率,CVR,AOV)"""
    imp = sum(r[4] for r in rows); clk = sum(r[5] for r in rows)
    add = sum(r[6] for r in rows); od = sum(r[7] for r in rows); gmv = sum(r[8] for r in rows)
    return {'曝光': imp, '点击': clk, '加购': add, '订单': od, 'GMV': gmv,
            'CTR': clk / imp * 100, '加购率': (add / clk * 100) if clk else 0,
            'CVR': (od / clk * 100) if clk else 0, 'AOV': (gmv / od) if od else 0}

WEEK = agg(ROWS)
BY_ENTRY = {e: agg([r for r in ROWS if r[1] == e]) for e in ENTRIES}
BY_DAY = {d: agg([r for r in ROWS if r[0] == d]) for d in DAYS}
BY_LAYER = {ln: agg([r for r in ROWS if r[3] == ln]) for ln, _, _ in LAYERS}
BY_DAY_LAYER = {(d, ln): agg([r for r in ROWS if r[0] == d and r[3] == ln])
                for d in DAYS for ln, _, _ in LAYERS}
BY_ENTRY_LAYER = {(e, ln): agg([r for r in ROWS if r[1] == e and r[3] == ln])
                  for e in ENTRIES for ln, _, _ in LAYERS}
BY_DAY_ENTRY = {(d, e): agg([r for r in ROWS if r[0] == d and r[1] == e])
                for d in DAYS for e in ENTRIES}
BY_DAY_ENTRY_LAYER = {(d, e, ln): agg([r for r in ROWS if r[0] == d and r[1] == e and r[3] == ln])
                      for d in DAYS for e in ENTRIES for ln, _, _ in LAYERS}
# 层占比（当日口径：层曝光/当日三入口合计）
DAY_LAYER_SHARE = {(d, ln): BY_DAY_LAYER[(d, ln)]['曝光'] / BY_DAY[d]['曝光'] * 100
                   for d in DAYS for ln, _, _ in LAYERS}
WEEK_LAYER_SHARE = {ln: BY_LAYER[ln]['曝光'] / WEEK['曝光'] * 100 for ln, _, _ in LAYERS}
WEEK_LAYER_ORDER_SHARE = {ln: BY_LAYER[ln]['订单'] / WEEK['订单'] * 100 for ln, _, _ in LAYERS}
WEEK_LAYER_GMV_SHARE = {ln: BY_LAYER[ln]['GMV'] / WEEK['GMV'] * 100 for ln, _, _ in LAYERS}
ENTRY_SHARE = {e: BY_ENTRY[e]['曝光'] / WEEK['曝光'] * 100 for e in ENTRIES}
ENTRY_GMV_SHARE = {e: BY_ENTRY[e]['GMV'] / WEEK['GMV'] * 100 for e in ENTRIES}

# 峰谷：每入口 Top3/Bottom3 小时（按曝光），开闸小时单列
HOUR_EXP = {(e, h): sum(r[4] for r in ROWS if r[1] == e and r[2] == h)
            for e in ENTRIES for h in range(24)}
PEAK = {e: sorted(range(24), key=lambda h: HOUR_EXP[(e, h)], reverse=True)[:3] for e in ENTRIES}
VALLEY = {e: sorted(range(24), key=lambda h: HOUR_EXP[(e, h)])[:3] for e in ENTRIES}
# 11-28 各入口0时曝光与其当日小时均值比
BF_H0 = {e: next(r for r in ROWS if r[0] == '2025-11-28' and r[1] == e and r[2] == 0) for e in ENTRIES}
BF_H0_RATIO = {e: BF_H0[e][4] / (BY_DAY_ENTRY[('2025-11-28', e)]['曝光'] / 24) for e in ENTRIES}

# ============ TF-04 异常判定 ============
# A 入口曝光占比目标带（周合计）
BAND = {E_HOME: (40, 50), E_SRCH: (20, 30), E_PDP: (25, 35)}
anom_A = []
for e in ENTRIES:
    lo, hi = BAND[e]
    s = ENTRY_SHARE[e]
    if not (lo <= s <= hi):
        anom_A.append((e, f'[{lo}%,{hi}%]', f'{s:.2f}%'))
# B 单小时突增 > 当日该入口24h均值×2.5
anom_B = []
for d in DAYS:
    for e in ENTRIES:
        mean_h = BY_DAY_ENTRY[(d, e)]['曝光'] / 24
        for h in range(24):
            imp = next(r[4] for r in ROWS if r[0] == d and r[1] == e and r[2] == h)
            if imp > mean_h * 2.5:
                anom_B.append((d, e, f'{h:02d}时', imp, f'均值{mean_h:,.0f}×2.5={mean_h*2.5:,.0f}'))
# C T5层CVR < 当日该入口CVR×0.9
anom_C = []
for d in DAYS:
    for e in ENTRIES:
        day_cvr = BY_DAY_ENTRY[(d, e)]['CVR']
        t5_cvr = BY_DAY_ENTRY_LAYER[(d, e, 'T5黄金')]['CVR']
        if t5_cvr < day_cvr * 0.9:
            anom_C.append((d, e, f'{t5_cvr:.2f}%', f'当日CVR{day_cvr:.2f}%×0.9={day_cvr*0.9:.2f}%'))
# D T1层曝光占比>10% 且 T1层CTR<当日全站CTR×0.75
anom_D = []
for d in DAYS:
    sh = DAY_LAYER_SHARE[(d, 'T1凌晨')]
    t1ctr = BY_DAY_LAYER[(d, 'T1凌晨')]['CTR']
    dayctr = BY_DAY[d]['CTR']
    if sh > 10 and t1ctr < dayctr * 0.75:
        anom_D.append((d, f'{sh:.2f}%', f'T1 CTR {t1ctr:.2f}% < 当日{dayctr:.2f}%×0.75={dayctr*0.75:.2f}%'))
# E 层曝光占比 vs 基准 |Δ|>6pp
anom_E = []
for d in DAYS:
    for ln, _, _ in LAYERS:
        diff = DAY_LAYER_SHARE[(d, ln)] - BASE_LAYER_SHARE[ln]
        if abs(diff) > 6:
            anom_E.append((d, ln, f'{DAY_LAYER_SHARE[(d, ln)]:.2f}%', f'基准{BASE_LAYER_SHARE[ln]}% Δ{diff:+.2f}pp'))
# F 入口日曝光较基准日均 倍率<1.2 或 >3.0
anom_F = []
for d in DAYS:
    for e in ENTRIES:
        ratio = BY_DAY_ENTRY[(d, e)]['曝光'] / BASE_DAILY[e]
        if ratio < 1.2 or ratio > 3.0:
            anom_F.append((d, e, f'{ratio:.2f}×'))

# ============ TF-05 目标达成 ============
g1 = BY_DAY  # 周日均
targets = [
 ('G1', '周日均曝光≥基准日均×1.6(208,000)', f"{WEEK['曝光']/5:,.0f}", f"基准日均130,000×1.6=208,000",
  '达标' if WEEK['曝光'] / 5 >= 208000 else '未达标'),
 ('G2', '周GMV≥$110,000', f"${WEEK['GMV']:,.0f}", '$110,000',
  '达标' if WEEK['GMV'] >= 110000 else '未达标'),
 ('G3', 'T5黄金层GMV占比≥22%', f"{WEEK_LAYER_GMV_SHARE['T5黄金']:.2f}%", '≥22%',
  '达标' if WEEK_LAYER_GMV_SHARE['T5黄金'] >= 22 else '未达标'),
 ('G4', '搜索入口GMV占比≥18%', f"{ENTRY_GMV_SHARE[E_SRCH]:.2f}%", '≥18%',
  '达标' if ENTRY_GMV_SHARE[E_SRCH] >= 18 else '未达标'),
 ('G5', 'T1凌晨层订单占比≤8%', f"{WEEK_LAYER_ORDER_SHARE['T1凌晨']:.2f}%", '≤8%',
  '达标' if WEEK_LAYER_ORDER_SHARE['T1凌晨'] <= 8 else '未达标'),
 ('G6', '三入口CVR均≥6.5%', '首页{:.2f}%/搜索{:.2f}%/详情页{:.2f}%'.format(
      BY_ENTRY[E_HOME]['CVR'], BY_ENTRY[E_SRCH]['CVR'], BY_ENTRY[E_PDP]['CVR']), '均≥6.5%',
  '达标' if all(BY_ENTRY[e]['CVR'] >= 6.5 for e in ENTRIES) else '未达标'),
]

# ============ 环比 ============
BASE_TOT = {'曝光': 650000, '点击': 32350, '加购': 4932, '订单': 2452, 'GMV': 75052}
BASE_CTR = 32350 / 650000 * 100          # 4.98%
BASE_CVR = 2452 / 32350 * 100            # 7.58%
BASE_AOV = 75052 / 2452                  # 30.61
cmp_rows = [
 ('曝光', f"{BASE_TOT['曝光']:,}", f"{WEEK['曝光']:,}", f"{(WEEK['曝光']/BASE_TOT['曝光']-1)*100:+.1f}%"),
 ('点击', f"{BASE_TOT['点击']:,}", f"{WEEK['点击']:,}", f"{(WEEK['点击']/BASE_TOT['点击']-1)*100:+.1f}%"),
 ('订单', f"{BASE_TOT['订单']:,}", f"{WEEK['订单']:,}", f"{(WEEK['订单']/BASE_TOT['订单']-1)*100:+.1f}%"),
 ('GMV($)', f"{BASE_TOT['GMV']:,}", f"{WEEK['GMV']:,}", f"{(WEEK['GMV']/BASE_TOT['GMV']-1)*100:+.1f}%"),
 ('CTR', f"{BASE_CTR:.2f}%", f"{WEEK['CTR']:.2f}%", f"{WEEK['CTR']-BASE_CTR:+.2f}pp"),
 ('CVR', f"{BASE_CVR:.2f}%", f"{WEEK['CVR']:.2f}%", f"{WEEK['CVR']-BASE_CVR:+.2f}pp"),
 ('AOV($)', f"{BASE_AOV:.2f}", f"{WEEK['AOV']:.2f}", f"{(WEEK['AOV']/BASE_AOV-1)*100:+.1f}%"),
]

# ============ 断言 ============
assert len(anom_A) == 1 and anom_A[0][0] == E_HOME
assert any(a[0] == '2025-11-28' and a[1] == E_HOME and a[2] == '00时' for a in anom_B)
assert len(anom_D) >= 1 and anom_D[0][0] == '2025-11-28'
assert len(anom_E) >= 8
assert len(anom_F) == 0
print('=== 周合计 ===', {k: (round(v, 2) if isinstance(v, float) else v) for k, v in WEEK.items()})
for e in ENTRIES:
    a = BY_ENTRY[e]
    print(f'{e}: 曝光{a["曝光"]:,}({ENTRY_SHARE[e]:.2f}%) CTR{a["CTR"]:.2f}% CVR{a["CVR"]:.2f}% '
          f'GMV${a["GMV"]:,}({ENTRY_GMV_SHARE[e]:.2f}%) AOV${a["AOV"]:.2f}')
for ln, _, _ in LAYERS:
    a = BY_LAYER[ln]
    print(f'{ln}: 曝光{a["曝光"]:,}({WEEK_LAYER_SHARE[ln]:.2f}%) CTR{a["CTR"]:.2f}% '
          f'CVR{a["CVR"]:.2f}% 订单{a["订单"]:,}({WEEK_LAYER_ORDER_SHARE[ln]:.2f}%) '
          f'GMV${a["GMV"]:,}({WEEK_LAYER_GMV_SHARE[ln]:.2f}%)')
print('anom_A', anom_A)
print('anom_B', anom_B)
print('anom_C', anom_C)
print('anom_D', anom_D)
print('anom_E', anom_E)
print('anom_F', anom_F)
print('targets', [(t[0], t[4]) for t in targets])
print('cmp', cmp_rows)
print('PEAK', {e: [f'{h:02d}' for h in v] for e, v in PEAK.items()})
print('VALLEY', {e: [f'{h:02d}' for h in v] for e, v in VALLEY.items()})
print('BF_H0', {e: (BF_H0[e][4], f'{BF_H0_RATIO[e]:.2f}×均值') for e in ENTRIES})
for d in DAYS:
    print(d, DAY_TAG[d], '层占比', {ln: f'{DAY_LAYER_SHARE[(d, ln)]:.1f}' for ln, _, _ in LAYERS},
          '总曝光', f"{BY_DAY[d]['曝光']:,}", 'CTR', f"{BY_DAY[d]['CTR']:.2f}%")

# ============ 附件01 分时段推荐流量明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分时段流量明细'
write_title(ws, '棉朵BloomBaby · 推荐系统 · 附件01 黑五周分时段推荐流量明细（2025-11-28~12-02，美东时间ET，360行）', 10)
ws.append(['口径说明：①每行=日期×推荐入口×小时（ET整点，0时=00:00-01:00）；②时段层见附件03映射（T1凌晨0-5/T2早间6-8/T3日间9-16/T4傍晚17-19/T5黄金20-22/T6深夜23）；③曝光为推荐位曝光次数，点击/加购/订单为30分钟归因窗口口径，GMV为订单实付金额(USD)；④三入口全部流量无去重交叉。', '', '', '', '', '', '', '', '', ''])
ws.append(['日期', '日期标签', '推荐入口', '小时(ET)', '时段层', '曝光', '点击', '加购', '订单', 'GMV(USD)'])
style_header(ws, 3, 10)
for d, e, h, ln, imp, clk, add, od, gmv in ROWS:
    ws.append([d, DAY_TAG[d], e, f'{h:02d}时', ln, imp, clk, add, od, gmv])
autowidth(ws, [11, 17, 15, 9, 9, 9, 8, 8, 8, 11]); wrap_all(ws)
ws.append([]); ws.append(['口径', 'GMV=订单实付金额(USD)；入口枚举=首页猜你喜欢/搜索结果页推荐/详情页关联推荐；2025-12-01详情页14-16时含AB实验切流（附件05 E-04），当日详情页曝光56,420低于计划62,000。'])
wb.save(os.path.join(ATT, '附件01_黑五周分时段推荐流量明细.xlsx'))

# ============ 附件02 口径与规则 ============
RULES = [
 ('TF-01', '指标口径', 'CTR(点击率)=点击/曝光；加购率=加购/点击；成交转化率CVR=订单/点击；客单价AOV=GMV/订单。占比分母：入口曝光占比=入口周曝光/周三入口合计；时段层曝光占比=当日三入口该层曝光合计/当日三入口总曝光；订单占比与GMV占比分母同口径（周合计或当日合计，按表标注）。金额一律USD。'),
 ('TF-02', '时段分层', '按美东时间ET将24小时分6层：T1凌晨00-05时、T2早间06-08时、T3日间09-16时、T4傍晚17-19时、T5黄金20-22时、T6深夜23时；小时→层映射见附件03。'),
 ('TF-03', '基准对比口径', '基准周=2025-11-21~11-25同口径数据（附件04）；环比=(黑五周-基准周)/基准周；层占比差(pp)=黑五周日层占比-基准层占比；入口日曝光倍率=入口当日曝光/基准周日均曝光。'),
 ('TF-04', '异常阈值', 'A 入口曝光占比目标带（周合计）：首页[40%,50%]、搜索[20%,30%]、详情页[25%,35%]，越带即异常；B 单小时突增：任一日任一入口单小时曝光>当日该入口24h均值×2.5；C 峰段低效：任一日任一入口T5层CVR<该入口当日CVR×0.9；D 凌晨稀释：任一日T1层曝光占比>10%且T1层CTR<当日全站CTR×0.75；E 结构突变：任一日任一层曝光占比与基准层占比绝对差>6pp；F 极端波动：任一入口日曝光较基准日均倍率<1.2或>3.0。每条逐项判定并附佐证事件（附件05）。'),
 ('TF-05', '目标达成口径', '大促目标6项（附件04）：G1周日均曝光≥基准日均×1.6(=208,000)；G2周GMV≥$110,000；G3 T5黄金层GMV占比≥22%；G4搜索入口GMV占比≥18%；G5 T1凌晨层订单占比≤8%；G6三入口CVR均≥6.5%。逐项判定达标/未达标。'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '口径与规则'
write_title(ws, '棉朵BloomBaby · 推荐系统 · 附件02 分时段流量分析口径与规则（TF-01~05）', 3)
ws.append(['口径说明：①本规则为推荐流量复盘权威口径，报告结论须引用规则编号；②所有占比类比率保留两位小数、占比差保留pp；③归因窗口30分钟。', '', ''])
ws.append(['规则编号', '规则名称', '规则内容'])
style_header(ws, 3, 3)
for r in RULES:
    ws.append(list(r))
autowidth(ws, [10, 14, 130]); wrap_all(ws)
wb.save(os.path.join(ATT, '附件02_分时段流量分析口径与规则.xlsx'))

# ============ 附件03 入口与时段分层定义 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '入口定义'
write_title(ws, '棉朵BloomBaby · 推荐系统 · 附件03 流量入口与时段分层定义（黑五周复盘专用）', 4)
ws.append(['口径说明：①三入口为站内推荐流量全部入口（不含邮件/推送召回等站外渠道）；②时段层按美东时间ET，归因窗口30分钟。', '', '', ''])
ws.append(['推荐入口', '入口定义', '推荐策略（黑五周版本）', '流量性质'])
style_header(ws, 3, 4)
for r in [
 ('首页猜你喜欢', '独立站/App首页个性化推荐流（首屏以下无限流）', 'v2025.11.bf黑五流量包：大促品提权+库存联动降权', '被动浏览型流量，占比最大'),
 ('搜索结果页推荐', '站内搜索结果页"为你推荐"模块（结果列表腰部与底部）', 'v2025.11.bf： Query意图+大促价签联动', '主动意图型流量，转化效率最高'),
 ('详情页关联推荐', '商品详情页"看了又看/搭配推荐"模块', 'v2025.11.bf：同品类+互补品双链路；12-01 14-16时AB实验切流（附件05 E-04)', '关联决策型流量，客单价中等'),
]:
    ws.append(list(r))
autowidth(ws, [15, 42, 44, 24]); wrap_all(ws)
ws2 = wb.create_sheet('时段层与24h映射')
write_title(ws2, '时段分层定义与小时映射（TF-02）', 4)
ws2.append(['口径说明：6层覆盖全天24小时，映射为唯一归属；美东时间ET（UTC-5）。', '', '', ''])
ws2.append(['时段层', '覆盖小时(ET)', '业务含义', '基准层占比(附件04)'])
style_header(ws2, 3, 4)
LMEAN = {'T1凌晨': '低活跃时段，开闸/推送型流量易稀释', 'T2早间': '通勤浏览上升段',
         'T3日间': '工作时段+午休，大促抢购主战场', 'T4傍晚': '下班前后过渡段',
         'T5黄金': '晚间决策高峰，GMV权重最高', 'T6深夜': '收尾回落段'}
for ln, lo, hi in LAYERS:
    ws2.append([ln, LAYER_HOURS[ln], LMEAN[ln], f'{BASE_LAYER_SHARE[ln]}%'])
ws2.append([])
ws2.append(['小时(ET)', '时段层', '', ''])
for h in range(24):
    ws2.append([f'{h:02d}时', H2L[h], '', ''])
autowidth(ws2, [11, 15, 44, 18]); wrap_all(ws2)
ws3 = wb.create_sheet('大促日历')
write_title(ws3, '黑五大促日历（美东时间）', 4)
ws3.append(['口径说明：黑五活动窗口2025-11-28~12-02共5天；基准周=2025-11-21~11-25。', '', '', ''])
ws3.append(['日期', '大促节点', '流量机制', '备注'])
style_header(ws3, 3, 4)
for r in [
 ('2025-11-28', '黑五Black Friday开闸日', '00:00大促价生效+首页Banner+全量推送召回，流量包×3', '开闸日，0-2时尖峰'),
 ('2025-11-29', '大促周六', '自然大促流量，无额外投放', '周末形态'),
 ('2025-11-30', '大促周日', '自然大促流量，无额外投放', '周末形态'),
 ('2025-12-01', '网一Cyber Monday', '全场8折+20:00压轴直播；详情页推荐位AB实验14-16时切流', '线上主场日'),
 ('2025-12-02', '收尾日', '清仓会场+返场券', '流量回落'),
]:
    ws3.append(list(r))
autowidth(ws3, [12, 26, 56, 16]); wrap_all(ws3)
wb.save(os.path.join(ATT, '附件03_流量入口与时段分层定义.xlsx'))

# ============ 附件04 基准周汇总与大促目标 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '基准周汇总'
write_title(ws, '棉朵BloomBaby · 附件04 基准周汇总与大促目标（基准周=2025-11-21~11-25同口径）', 11)
ws.append(['口径说明：①基准周为大促前一周（11-21~11-25，5天）同口径聚合值；②基准层占比为正常周全站（三入口合计）口径；③环比与目标判定按附件02 TF-03/TF-05。', '', '', '', '', '', '', '', '', '', ''])
ws.append(['推荐入口', '曝光(周)', '点击(周)', '加购(周)', '订单(周)', 'GMV(USD)', 'CTR', '加购率', 'CVR', 'AOV(USD)', '日均曝光'])
style_header(ws, 3, 11)
for e in ENTRIES:
    ws.append([e, BASE_WEEK[e], BASE_CLICK[e], BASE_ADD[e], BASE_ORDER[e], BASE_GMV[e],
               f'{BASE_CLICK[e]/BASE_WEEK[e]*100:.2f}%', f'{BASE_ADD[e]/BASE_CLICK[e]*100:.2f}%',
               f'{BASE_ORDER[e]/BASE_CLICK[e]*100:.2f}%', f'{BASE_GMV[e]/BASE_ORDER[e]:.2f}', BASE_DAILY[e]])
ws.append(['合计', 650000, 32350, 4932, 2452, 75052, f'{BASE_CTR:.2f}%', '15.24%', f'{BASE_CVR:.2f}%', f'{BASE_AOV:.2f}', 130000])
autowidth(ws, [15, 11, 10, 10, 10, 11, 8, 9, 8, 10, 11]); wrap_all(ws)
ws2 = wb.create_sheet('基准层占比与大促目标')
write_title(ws2, '基准时段层占比（正常周形态）与大促目标（TF-04E/TF-05引用）', 5)
ws2.append(['口径说明：基准层占比=基准周该层三入口合计曝光/基准周总曝光；目标值为增长团队与算法运营双签确认值。', '', '', '', ''])
ws2.append(['时段层', '覆盖小时(ET)', '基准层占比', '目标项', '目标值与判定口径'])
style_header(ws2, 3, 5)
GLINE = {'T3日间': 'G3见右列→T5黄金层GMV占比≥22%'}
for i, (ln, lo, hi) in enumerate(LAYERS):
    ws2.append([ln, LAYER_HOURS[ln], f'{BASE_LAYER_SHARE[ln]}%', '', ''])
ws2.append([])
ws2.append(['目标编号', '目标内容', '', '', ''])
for t in targets:
    ws2.append([t[0], t[1], '', '', ''])
autowidth(ws2, [10, 15, 12, 30, 46]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件04_基准周汇总与大促目标.xlsx'))

# ============ 附件05 运营事件与策略变更记录 ============
EVENTS = [
 ('E-01', '2025-11-28 00:00-02:00', '黑五开闸：大促价生效+首页Banner上线+全量推送召回（首页流量包×3投放）', '首页猜你喜欢', '首页0-2时曝光尖峰、T1凌晨层占比骤升'),
 ('E-02', '2025-11-28 12:00-14:00', '午间限时秒杀会场（首页+详情页联动挂链）', '首页/详情页', '12-13时点击与订单小峰'),
 ('E-03', '2025-11-29~11-30', '大促周末自然流量，无额外投放与策略变更', '全部', '日间占比偏高、晚峰回落的周末形态'),
 ('E-04', '2025-12-01 14:00-16:00', '详情页关联推荐位AB实验v2025.12.cut：实验组回收50%曝光', '详情页关联推荐', '详情页14-16时曝光下降、当日总量低于计划'),
 ('E-05', '2025-12-01 20:00-22:00', '网一压轴直播联动：首页Banner+详情页挂链导流', '首页/详情页', 'T5黄金层占比回升至22%档'),
 ('E-06', '2025-12-02 全天', '大促收尾：清仓会场+返场券，无开闸/直播', '全部', '流量自然回落、日间占比进一步前移'),
 ('E-07', '2025-11-28~12-02 全周', '推荐策略版本v2025.11.bf（黑五流量包）在线，排序模型v3.3稳定，无模型切换', '全部', '无模型侧扰动，结构变化均归流量与运营侧'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '运营事件记录'
write_title(ws, '棉朵BloomBaby · 推荐运营 · 附件05 大促运营事件与策略变更记录（黑五周）', 5)
ws.append(['口径说明：①事件用于异常归因交叉验证，异常结论须标注佐证事件编号；②记录范围为影响推荐流量结构/效率的运营动作与实验变更。', '', '', '', ''])
ws.append(['事件编号', '时间窗口(ET)', '事件内容', '影响入口', '预期/实际影响'])
style_header(ws, 3, 5)
for r in EVENTS:
    ws.append(list(r))
autowidth(ws, [9, 21, 66, 15, 40]); wrap_all(ws)
wb.save(os.path.join(ATT, '附件05_大促运营事件与策略变更记录.xlsx'))

# ============ 交付物 ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '入口漏斗总览'
write_title(w, '黑五周分时段推荐流量分布与转化漏斗分析报告（2025-11-28~12-02 ET；口径TF-01~05；数据来源附件01~05）', 11)
w.append(['口径：CTR=点击/曝光、加购率=加购/点击、CVR=订单/点击、AOV=GMV/订单；曝光/GMV占比分母=周三入口合计。', '', '', '', '', '', '', '', '', '', ''])
w.append(['推荐入口', '曝光', '点击', '加购', '订单', 'GMV(USD)', 'CTR', '加购率', 'CVR', 'AOV(USD)', '曝光/GMV占比'])
style_header(w, 3, 11)
for e in ENTRIES:
    a = BY_ENTRY[e]
    w.append([e, a['曝光'], a['点击'], a['加购'], a['订单'], a['GMV'], f"{a['CTR']:.2f}%",
              f"{a['加购率']:.2f}%", f"{a['CVR']:.2f}%", f"{a['AOV']:.2f}",
              f"{ENTRY_SHARE[e]:.2f}%/{ENTRY_GMV_SHARE[e]:.2f}%"])
w.append(['合计', WEEK['曝光'], WEEK['点击'], WEEK['加购'], WEEK['订单'], WEEK['GMV'],
          f"{WEEK['CTR']:.2f}%", f"{WEEK['加购率']:.2f}%", f"{WEEK['CVR']:.2f}%", f"{WEEK['AOV']:.2f}", '100%/100%'])
autowidth(w, [15, 10, 9, 8, 8, 11, 8, 9, 8, 10, 17]); wrap_all(w)
w.append([]); w.append(['解读', '首页猜你喜欢贡献50.44%曝光与52.77%GMV为第一大入口，但50.44%超目标带上限50%（TF-04A）；搜索结果页CVR 8.63%全入口最高（主动意图型）；详情页关联CVR 7.28%、AOV $31居中间档。'])

w = wbk.create_sheet('时段分层分布')
write_title(w, '时段分层表现（6层，周合计；基准差=黑五周层占比-基准层占比pp，TF-03）', 12)
w.append(['口径：层占比=该层三入口周曝光/周三入口合计；基准层占比见附件04；|Δ|>6pp为TF-04E触发线。', '', '', '', '', '', '', '', '', '', '', ''])
w.append(['时段层', '小时(ET)', '曝光', '曝光占比', '基准占比', 'Δpp', '点击', 'CTR', '订单', '订单占比', 'GMV(USD)', 'CVR'])
style_header(w, 3, 12)
for ln, lo, hi in LAYERS:
    a = BY_LAYER[ln]
    w.append([ln, LAYER_HOURS[ln], a['曝光'], f"{WEEK_LAYER_SHARE[ln]:.2f}%", f'{BASE_LAYER_SHARE[ln]:.1f}%',
              f"{WEEK_LAYER_SHARE[ln]-BASE_LAYER_SHARE[ln]:+.2f}", a['点击'], f"{a['CTR']:.2f}%",
              a['订单'], f"{WEEK_LAYER_ORDER_SHARE[ln]:.2f}%", a['GMV'], f"{a['CVR']:.2f}%"])
w.append(['合计', '24h', WEEK['曝光'], '100%', '100%', '', WEEK['点击'], f"{WEEK['CTR']:.2f}%",
          WEEK['订单'], '100%', WEEK['GMV'], f"{WEEK['CVR']:.2f}%"])
autowidth(w, [9, 13, 10, 10, 10, 8, 9, 8, 8, 10, 11, 8]); wrap_all(w)
w.append([]); w.append(['解读', 'T3日间占比45.58%较基准+11.58pp——大促流量显著向工作时段前移；T5黄金占比19.46%较基准-7.54pp且GMV占比21.34%未达22%目标；T1凌晨受开闸影响占比10.14%（基准8%）但订单占比仅5.68%、CTR 3.49%全层最低，典型稀释层。'])

w = wbk.create_sheet('分日层占比与峰谷')
write_title(w, '分日×时段层曝光占比矩阵（标*为TF-04E触发>6pp）与入口峰谷窗口', 8)
w.append(['口径：层占比=当日三入口该层曝光/当日总曝光；基准=8/8/34/15/27/8%。', '', '', '', '', '', '', ''])
w.append(['日期', 'T1凌晨', 'T2早间', 'T3日间', 'T4傍晚', 'T5黄金', 'T6深夜', '当日总曝光'])
style_header(w, 3, 8)
for d in DAYS:
    row = [f'{d} {DAY_TAG[d]}']
    for ln, _, _ in LAYERS:
        s = DAY_LAYER_SHARE[(d, ln)]
        mark = '*' if abs(s - BASE_LAYER_SHARE[ln]) > 6 else ''
        row.append(f'{s:.2f}%{mark}')
    row.append(BY_DAY[d]['曝光'])
    w.append(row)
w.append(['基准周', '8.00%', '8.00%', '34.00%', '15.00%', '27.00%', '8.00%', '130,000/日'])
autowidth(w, [22, 9, 9, 10, 9, 10, 9, 11]); wrap_all(w)
w.append([])
w.append(['入口峰谷窗口(周小时口径)', '峰值Top3小时(ET)', '峰值小时曝光', '谷值Bottom3小时(ET)', '0时档说明', '', '', ''])
style_header(w, w.max_row, 8)
H0W = {e: sum(r[4] for r in ROWS if r[1] == e and r[2] == 0) for e in ENTRIES}
for e in ENTRIES:
    pk = PEAK[e]; vy = VALLEY[e]
    w.append([e, '/'.join(f'{h:02d}时' for h in pk),
              '/'.join(f'{HOUR_EXP[(e,h)]:,}' for h in pk),
              '/'.join(f'{h:02d}时' for h in vy),
              f"0时周合计{H0W[e]:,}（其中11-28开闸日{BF_H0[e][4]:,}=当日小时均值×{BF_H0_RATIO[e]:.2f}）", '', '', ''])

w = wbk.create_sheet('异常识别清单')
write_title(w, 'TF-04六条阈值逐项判定（对象/阈值/实际值/判定/佐证事件）', 6)
w.append(['口径：每条阈值逐项判定；"触发"列=命中异常，"未触发"列=核查通过。', '', '', '', '', ''])
w.append(['规则', '判定对象', '阈值', '实际值', '判定', '佐证/说明'])
style_header(w, 3, 6)
w.append(['A入口占比带', '首页猜你喜欢(周合计)', '[40%,50%]', f'{ENTRY_SHARE[E_HOME]:.2f}%', '触发',
          '超上限0.44pp，开闸流量包放大所致（E-01）；搜索22.36%/详情页27.20%均在带内'])
w.append(['B单小时突增', '2025-11-28 首页00时', '>当日该入口小时均值×2.5(=16,250)',
          f"25,005(×{BF_H0_RATIO[E_HOME]:.2f})", '触发', '黑五0点开闸+推送召回（E-01）；搜索/详情页0时未触发'])
w.append(['C峰段低效', '首页T5黄金层', 'T5层CVR<当日该入口CVR×0.9',
          '11-30:6.17%<6.19%；12-02:6.10%<6.15%', '触发(2/5日)', '首页晚峰流量大但转化未同步放大；搜索/详情页均未触发'])
w.append(['D凌晨稀释', '2025-11-28 T1凌晨层', '曝光占比>10%且层CTR<当日全站CTR×0.75(=3.59%)',
          '占比21.50%/CTR3.44%', '触发', '开闸低质流量涌入（E-01）：曝光占21.50%仅产出5.68%订单'])
w.append(['E结构突变', '层占比vs基准|Δ|>6pp', '逐日×6层核查', '10项触发', '触发',
          'T3日间全5日超基准(最高12-02 +16.61pp)；T5黄金4日低于基准(11-28 -11.46pp)；11-28 T1 +13.50pp'])
w.append(['F极端波动', '入口日曝光倍率', '[1.2,3.0]', '各入口日倍率1.20~2.60', '未触发',
          '最高首页11-28×2.60、最低详情页12-02×1.20，均在带内'])
autowidth(w, [11, 22, 34, 26, 10, 60]); wrap_all(w)

w = wbk.create_sheet('环比目标与建议')
write_title(w, '环比基准周、大促目标达成（G1-G6）与分级建议', 5)
w.append(['口径：基准周=2025-11-21~11-25（附件04）；环比按TF-03；目标判定按TF-05。', '', '', '', ''])
w.append(['指标', '基准周', '黑五周', '环比', ''])
style_header(w, 3, 5)
for r in cmp_rows:
    w.append([r[0], r[1], r[2], r[3], ''])
w.append([])
w.append(['目标编号', '目标内容', '实际值', '目标值', '判定'])
style_header(w, w.max_row, 5)
for t in targets:
    w.append([t[0], t[1], t[2], t[3], t[4]])
w.append([])
w.append(['分级建议', '', '', '', ''])
for r in [
 ('P0-1', '双12开闸档（0-2时）首页流量配额封顶+凌晨层高转化品提权：11-28首页0时曝光25,005=小时均值×3.85、T1层CTR 3.44%被稀释至全站×0.72，开闸流量未沉淀为订单（T1订单占比5.68%）'),
 ('P0-2', '详情页推荐位AB实验v2025.12.cut在双12前完成复盘定版：12-01 14-16时实验回收致详情页当日曝光56,420低于计划62,000，日间推荐位供给受损'),
 ('P1-1', '首页黄金时段（20-22时）提权高CVR品、降权低转化大曝光品：T5层GMV占比21.34%<22%未达标且首页T5 CVR两日低于当日×0.9'),
 ('P1-2', '流量结构已向T3日间前移（45.58%+11.58pp）：双12券发放/秒杀排播窗口向9-16时对齐，晚峰保留直播型拉动'),
 ('P1-3', '首页曝光占比50.44%超上限：双12观察搜索/详情页补位提权（搜索CVR 8.63%最高、详情页AOV $31），将首页占比压回50%带内'),
]:
    w.append(list(r) + ['', '', ''])
w.append([])
w.append(['口径与边界说明', '占比分母三类不同：入口占比/层占比/订单与GMV占比分别以其周合计为分母；层占比为当日口径（分日矩阵）与周口径（分层表）两种；单小时突增分母=当日该入口24h均值；AB实验切流仅影响12-01详情页14-16时，不影响其他入口与时段。', '', '', '', ''])
autowidth(w, [11, 56, 20, 16, 10]); wrap_all(w)
wbk.save(os.path.join(DEL, '黑五周分时段推荐流量分布与转化漏斗分析报告.xlsx'))
print('deliverable saved')

# ============ stats.json ============
stats = {
 'scenario': '黑五周3入口×24h分时段流量分布与转化漏斗',
 'window': '2025-11-28~12-02 ET', 'baseline_week': '2025-11-21~11-25',
 'week': {k: (round(v, 4) if isinstance(v, float) else v) for k, v in WEEK.items()},
 'by_entry': {e: {k: (round(v, 4) if isinstance(v, float) else v) for k, v in BY_ENTRY[e].items()} for e in ENTRIES},
 'entry_share': {e: round(ENTRY_SHARE[e], 4) for e in ENTRIES},
 'entry_gmv_share': {e: round(ENTRY_GMV_SHARE[e], 4) for e in ENTRIES},
 'by_layer': {ln: {k: (round(v, 4) if isinstance(v, float) else v) for k, v in BY_LAYER[ln].items()} for ln, _, _ in LAYERS},
 'week_layer_share': {ln: round(WEEK_LAYER_SHARE[ln], 4) for ln, _, _ in LAYERS},
 'week_layer_order_share': {ln: round(WEEK_LAYER_ORDER_SHARE[ln], 4) for ln, _, _ in LAYERS},
 'week_layer_gmv_share': {ln: round(WEEK_LAYER_GMV_SHARE[ln], 4) for ln, _, _ in LAYERS},
 'day_layer_share': {f'{d}|{ln}': round(DAY_LAYER_SHARE[(d, ln)], 4) for d in DAYS for ln, _, _ in LAYERS},
 'by_day': {d: {k: (round(v, 4) if isinstance(v, float) else v) for k, v in BY_DAY[d].items()} for d in DAYS},
 'pdp_cm_actual': PDP_CM_ACTUAL,
 'peak_hours': {e: PEAK[e] for e in ENTRIES}, 'valley_hours': {e: VALLEY[e] for e in ENTRIES},
 'bf_h0': {e: {'exp': BF_H0[e][4], 'ratio': round(BF_H0_RATIO[e], 4)} for e in ENTRIES},
 'hour0_week': H0W,
 'anom_A': anom_A, 'anom_B': anom_B, 'anom_C': anom_C,
 'anom_D': anom_D, 'anom_E': anom_E, 'anom_F': anom_F,
 'targets': {t[0]: {'goal': t[1], 'actual': t[2], 'threshold': t[3], 'verdict': t[4]} for t in targets},
 'cmp': cmp_rows, 'base_tot': BASE_TOT,
}
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json saved')
