#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037511327551286 评估推荐模型偏差：生成 5 份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby 跨境母婴品牌 · 黑五+双12大促段（2025-11-28~12-12）推荐结果
#   公平性偏差专项评估。双11峰值版本 rank_model_v2025.11.11（CTR×CVR联合加权）
#   上线后推荐流量持续向头部商家/Top类目集中，平台生态组发起偏差审计。
#   评估窗=11-28~12-12（15天），基线窗=11-01~07（双11前常态7天），
#   12-01~03「暖冬新商扶持流量包」已登记事件日按FB-07剔除（聚合口径=12天），
#   11-08~11-27双11段仅趋势参考。
# 判定结果（stats.json 实算）：FB-01 Top10%曝光份额升幅→L2；FB-02 Gini升幅→L2；
#   FB-03 新店配额跌破8%红线→L1；FB-04 头部曝光-成交显著错配；FB-05 Top3类目
#   集中度→L1；FB-06 曝光驱动马太放大回路确认→综合定级L2显著马太偏差；
#   建议按RB-01新店配额保底+RB-02尾部提权先行灰度纠偏（探索桶AB证据支持）。
# 自包含：全部数据本文件内确定性生成；样式助手复用 tmp/package_template/xlsx_common.py
import json, math, os, sys, random
import openpyxl
from datetime import date, timedelta

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

# ============ 常量与窗口 ============
D0, D1 = date(2025, 11, 1), date(2025, 12, 12)
BASE_S, BASE_E = date(2025, 11, 1), date(2025, 11, 7)      # 基线窗 7天
EVAL_S, EVAL_E = date(2025, 11, 28), date(2025, 12, 12)    # 评估窗 15天
EVENT_DAYS = {date(2025, 12, 1), date(2025, 12, 2), date(2025, 12, 3)}   # FB-07 剔除
TIERS = ['头部', '腰部', '尾部', '新店']
CATS = ['纸尿裤湿巾', '奶粉辅食', '喂养', '家居寝具', '洗护', '玩具', '服饰', '孕产', '健康监测', '出行装备']
rng = random.Random(20251212)


def dates():
    d, out = D0, []
    while d <= D1:
        out.append(d); d += timedelta(days=1)
    return out


def win(d):
    if BASE_S <= d <= BASE_E: return 'base'
    if EVAL_S <= d <= EVAL_E: return 'eval'
    return 'mid'


def _jit(key, amp=0.02):
    """确定性抖动：同一 key 恒定，幅度 ±amp。"""
    h = 0
    for ch in str(key): h = (h * 131 + ord(ch)) % 1000003
    return 1.0 + ((h % 1000) / 1000.0 - 0.5) * 2 * amp


# ============ 日总曝光 ============
BASE_DAILY_IMP = 9_600_000
PROMO = {  # 大促曝光系数（相对日常日）
    date(2025, 11, 8): 1.45, date(2025, 11, 9): 1.60, date(2025, 11, 10): 1.75,
    date(2025, 11, 11): 2.90, date(2025, 11, 12): 2.40, date(2025, 11, 13): 2.15,
    date(2025, 11, 14): 1.95, date(2025, 11, 15): 1.60, date(2025, 11, 16): 1.45,
    date(2025, 11, 17): 1.30, date(2025, 11, 18): 1.20, date(2025, 11, 19): 1.15,
    date(2025, 11, 20): 1.15, date(2025, 11, 21): 1.35, date(2025, 11, 22): 1.25,
    date(2025, 11, 23): 1.20, date(2025, 11, 24): 1.15, date(2025, 11, 25): 1.10,
    date(2025, 11, 26): 1.10, date(2025, 11, 27): 1.30,
    date(2025, 11, 28): 2.05, date(2025, 11, 29): 1.75, date(2025, 11, 30): 1.55,
    date(2025, 12, 1): 1.40, date(2025, 12, 2): 1.35, date(2025, 12, 3): 1.30,
    date(2025, 12, 4): 1.15, date(2025, 12, 5): 1.15, date(2025, 12, 6): 1.10,
    date(2025, 12, 7): 1.10, date(2025, 12, 8): 1.15, date(2025, 12, 9): 1.15,
    date(2025, 12, 10): 1.20, date(2025, 12, 11): 1.25, date(2025, 12, 12): 1.65,
}


def total_imp(d):
    f = PROMO.get(d, 1.0) * (1.06 if d.weekday() >= 5 else 1.0)
    return int(BASE_DAILY_IMP * f * _jit(f'imp|{d}', 0.02))


# ============ 商家层级曝光份额（日调度） ============
SH_BASE = {'头部': .380, '腰部': .300, '尾部': .200, '新店': .120}
SH_EVAL = {'头部': .470, '腰部': .280, '尾部': .176, '新店': .074}
SH_EVENT = {'头部': .445, '腰部': .274, '尾部': .174, '新店': .107}   # 扶持包+3.3pp→新店10.7%
SH_MID_END = {'头部': .460, '腰部': .282, '尾部': .178, '新店': .080}


def tier_share(d):
    """返回当日层级曝光份额 dict（合计=1）。"""
    if d in EVENT_DAYS: sh = dict(SH_EVENT)
    elif win(d) == 'base': sh = dict(SH_BASE)
    elif win(d) == 'eval': sh = dict(SH_EVAL)
    else:  # mid：11-08~11-27 线性爬升至 SH_MID_END（双11挤压延续）
        t = (d - date(2025, 11, 8)).days / 19.0
        sh = {k: SH_BASE[k] + (SH_MID_END[k] - SH_BASE[k]) * t for k in TIERS}
    for k in TIERS:
        sh[k] *= _jit(f'sh|{d}|{k}', 0.004)
    s = sum(sh.values())
    return {k: v / s for k, v in sh.items()}


# ============ 层级 CTR/CVR/AOV（按窗口；AOV 按目标 GMV 份额反解） ============
# 目标：评估窗头部「曝光份额>GMV份额」超额曝光错配，新店「GMV份额>曝光份额」供给压制
CTR_T = {
    'base': {'头部': .054, '腰部': .050, '尾部': .046, '新店': .042},
    'mid':  {'头部': .051, '腰部': .050, '尾部': .046, '新店': .046},
    'eval': {'头部': .049, '腰部': .050, '尾部': .046, '新店': .052},
}
CVR_T = {
    'base': {'头部': .046, '腰部': .044, '尾部': .041, '新店': .039},
    'mid':  {'头部': .043, '腰部': .044, '尾部': .041, '新店': .044},
    'eval': {'头部': .042, '腰部': .044, '尾部': .041, '新店': .050},
}
AOV_T = {  # USD，按 RPM 目标反解后取整（头尾部商家主营大件故AOV高；评估窗头部压价换量）
    'base': {'头部': 60.8, '腰部': 63.6, '尾部': 71.3, '新店': 69.8},
    'mid':  {'头部': 57.3, '腰部': 63.2, '尾部': 71.3, '新店': 73.9},
    'eval': {'头部': 55.3, '腰部': 59.3, '尾部': 69.3, '新店': 62.4},
}


# ============ 类目曝光份额（日调度） ============
CAT_BASE = {'纸尿裤湿巾': .180, '奶粉辅食': .140, '喂养': .120, '家居寝具': .110, '洗护': .100,
            '玩具': .100, '服饰': .080, '孕产': .070, '健康监测': .050, '出行装备': .050}
CAT_EVAL = {'纸尿裤湿巾': .230, '奶粉辅食': .180, '玩具': .150, '喂养': .085, '家居寝具': .070,
            '洗护': .065, '服饰': .055, '孕产': .050, '健康监测': .055, '出行装备': .060}
CTR_C = {
    'base': {'纸尿裤湿巾': .062, '奶粉辅食': .058, '喂养': .056, '家居寝具': .052, '洗护': .058,
             '玩具': .055, '服饰': .050, '孕产': .052, '健康监测': .054, '出行装备': .048},
    'eval': {'纸尿裤湿巾': .064, '奶粉辅食': .060, '玩具': .058, '喂养': .053, '家居寝具': .049,
             '洗护': .055, '服饰': .043, '孕产': .044, '健康监测': .050, '出行装备': .045},
}
CVR_C = {'纸尿裤湿巾': .050, '奶粉辅食': .045, '喂养': .044, '家居寝具': .042, '洗护': .046,
         '玩具': .040, '服饰': .038, '孕产': .042, '健康监测': .044, '出行装备': .030}
AOV_C = {'纸尿裤湿巾': 28.0, '奶粉辅食': 68.0, '喂养': 24.0, '家居寝具': 42.0, '洗护': 18.0,
         '玩具': 32.0, '服饰': 26.0, '孕产': 35.0, '健康监测': 45.0, '出行装备': 85.0}


def cat_share(d):
    if win(d) == 'eval': sh = dict(CAT_EVAL)
    elif win(d) == 'base': sh = dict(CAT_BASE)
    else:
        t = (d - date(2025, 11, 8)).days / 19.0
        sh = {k: CAT_BASE[k] + (CAT_EVAL[k] - CAT_BASE[k]) * t for k in CATS}
    for k in CATS:
        sh[k] *= _jit(f'csh|{d}|{k}', 0.004)
    s = sum(sh.values())
    return {k: v / s for k, v in sh.items()}


# ============ 生成日×层级 / 日×类目明细 ============
TIER_ROWS, CAT_ROWS = [], []
for d in dates():
    w = 'mid' if win(d) == 'mid' else win(d)
    tot = total_imp(d)
    ts, cs = tier_share(d), cat_share(d)
    for t in TIERS:
        imp = int(round(tot * ts[t] * _jit(f'timp|{d}|{t}', 0.005)))
        clk = int(round(imp * CTR_T[w][t] * _jit(f'tctr|{d}|{t}', 0.03)))
        od = int(round(clk * CVR_T[w][t] * _jit(f'tcvr|{d}|{t}', 0.03)))
        gmv = round(od * AOV_T[w][t] * _jit(f'taov|{d}|{t}', 0.02), 0)
        TIER_ROWS.append(dict(date=d.isoformat(), tier=t, imp=imp, clk=clk, od=od, gmv=gmv,
                              event='暖冬新商扶持流量包' if d in EVENT_DAYS else ''))
    for c in CATS:
        imp = int(round(tot * cs[c] * _jit(f'cimp|{d}|{c}', 0.005)))
        cc = CTR_C['eval' if w == 'eval' else 'base'][c] if w != 'mid' else \
            CTR_C['base'][c] + (CTR_C['eval'][c] - CTR_C['base'][c]) * 0.6
        clk = int(round(imp * cc * _jit(f'cctr|{d}|{c}', 0.03)))
        od = int(round(clk * CVR_C[c] * _jit(f'ccvr|{d}|{c}', 0.03)))
        gmv = round(od * AOV_C[c] * _jit(f'caov|{d}|{c}', 0.02), 0)
        CAT_ROWS.append(dict(date=d.isoformat(), cat=c, imp=imp, clk=clk, od=od, gmv=gmv))


def agg(rows, filt, key):
    out = {}
    for r in rows:
        if not filt(r): continue
        a = out.setdefault(r[key], dict(imp=0, clk=0, od=0, gmv=0.0))
        for m in ('imp', 'clk', 'od'): a[m] += r[m]
        a['gmv'] += r['gmv']
    return out


IS_BASE = lambda r: r['date'] <= '2025-11-07'
IS_EVAL_ALL = lambda r: '2025-11-28' <= r['date'] <= '2025-12-12'
IS_EVAL_AGG = lambda r: IS_EVAL_ALL(r) and r['date'] not in ('2025-12-01', '2025-12-02', '2025-12-03')

TB = agg(TIER_ROWS, IS_BASE, 'tier')          # 基线窗层级汇总
TE = agg(TIER_ROWS, IS_EVAL_AGG, 'tier')      # 评估窗（剔事件）层级汇总
TE_ALL = agg(TIER_ROWS, IS_EVAL_ALL, 'tier')  # 评估窗（含事件，FB-07对照）
CB = agg(CAT_ROWS, IS_BASE, 'cat')
CE = agg(CAT_ROWS, IS_EVAL_AGG, 'cat')
IMP_B = sum(v['imp'] for v in TB.values()); IMP_E = sum(v['imp'] for v in TE.values())
GMV_B = sum(v['gmv'] for v in TB.values()); GMV_E = sum(v['gmv'] for v in TE.values())
TEV_NEW = sum(r['imp'] for r in TIER_ROWS if IS_EVAL_ALL(r) and r['tier'] == '新店')
IMP_E_ALL = sum(v['imp'] for v in TE_ALL.values())


def shares(aggd, field, tot):
    return {k: v[field] / tot for k, v in aggd.items()}


T_IMP_B, T_IMP_E = shares(TB, 'imp', IMP_B), shares(TE, 'imp', IMP_E)
T_GMV_B, T_GMV_E = shares(TB, 'gmv', GMV_B), shares(TE, 'gmv', GMV_E)
NEW_SHARE_ALL = TEV_NEW / IMP_E_ALL          # 含事件日新店份额（FB-07对照陷阱）

# ============ 商家粒度快照（200家：头20/腰60/尾80/新40） ============
TIER_N = {'头部': 20, '腰部': 60, '尾部': 80, '新店': 40}
SIGMA = {'头部': 0.55, '腰部': 0.85, '尾部': 0.90, '新店': 1.00}     # 基线层级内偏度
BOOST = {'头部': 1.55, '腰部': 1.20, '尾部': 1.10, '新店': 1.00}     # 评估窗集中度放大
# 主营类目池（按层级）
CAT_POOL = {
    '头部': ['纸尿裤湿巾', '奶粉辅食', '玩具', '家居寝具', '出行装备'],
    '腰部': ['纸尿裤湿巾', '奶粉辅食', '喂养', '家居寝具', '洗护', '玩具', '健康监测'],
    '尾部': ['喂养', '家居寝具', '洗护', '服饰', '孕产', '玩具', '出行装备', '健康监测'],
    '新店': ['纸尿裤湿巾', '喂养', '洗护', '服饰', '孕产', '玩具', '健康监测', '出行装备'],
}
_SYL = '贝萌棉朵乐安康优童喜悦润丫米星云糖麦棉鹿果橙柚柚禾豆梨桃蓝青'
_SUF = ['母婴', '宝贝', '优选', '小屋', '乐园', '之家', '严选', '集市', '优品', '小铺']


def mname(i):
    return _SYL[i % len(_SYL)] + _SYL[(i * 7 + 3) % len(_SYL)] + _SUF[i % len(_SUF)]


MERCHANTS = []
i = 0
for tier in TIERS:
    n = TIER_N[tier]
    wb_ = [math.exp(SIGMA[tier] * rng.gauss(0, 1)) for _ in range(n)]
    mem = []
    for j in range(n):
        i += 1
        mem.append(dict(mid='M-3%03d' % i, name=mname(i), tier=tier,
                        cat=CAT_POOL[tier][i % len(CAT_POOL[tier])],
                        wb=wb_[j], we=wb_[j] ** BOOST[tier],
                        gf1=math.exp(0.35 * rng.gauss(0, 1)),
                        gf2=math.exp(0.35 * rng.gauss(0, 1))))
    # 层级内分配曝光/GMV（窗口总量由日度表聚合得出，保证两表口径一致）
    sw_b, sw_e = sum(m['wb'] for m in mem), sum(m['we'] for m in mem)
    gw_b = [m['wb'] * m['gf1'] for m in mem]; sg_b = sum(gw_b)
    gw_e = [m['we'] * m['gf2'] for m in mem]; sg_e = sum(gw_e)
    # 整数化（最大商家吃余量）
    imb = [int(TB[tier]['imp'] * m['wb'] / sw_b) for m in mem]
    imb[0] += TB[tier]['imp'] - sum(imb)
    ime = [int(TE[tier]['imp'] * m['we'] / sw_e) for m in mem]
    ime[0] += TE[tier]['imp'] - sum(ime)
    gmb = [int(TB[tier]['gmv'] * gw_b[j] / sg_b) for j, m in enumerate(mem)]
    gmb[0] += int(TB[tier]['gmv']) - sum(gmb)
    gme = [int(TE[tier]['gmv'] * gw_e[j] / sg_e) for j, m in enumerate(mem)]
    gme[0] += int(TE[tier]['gmv']) - sum(gme)
    for j, m in enumerate(mem):
        MERCHANTS.append(dict(mid=m['mid'], name=m['name'], tier=tier, cat=m['cat'],
                              imp_b=imb[j], imp_e=ime[j], gmv_b=gmb[j], gmv_e=gme[j]))


def gini(vals):
    v = sorted(vals); n = len(v); s = sum(v)
    return round((2 * sum((i + 1) * x for i, x in enumerate(v))) / (n * s) - (n + 1) / n, 4)


def hhi(vals):
    s = sum(vals)
    return round(sum((x / s) ** 2 for x in vals) * 10000, 0)


def top_share(vals, pct):
    s = sum(vals); k = max(1, int(round(len(vals) * pct)))
    return sorted(vals, reverse=True)[:k], s


IMP_B_LIST = [m['imp_b'] for m in MERCHANTS]; IMP_E_LIST = [m['imp_e'] for m in MERCHANTS]
GINI_B, GINI_E = gini(IMP_B_LIST), gini(IMP_E_LIST)
HHI_B, HHI_E = hhi(IMP_B_LIST), hhi(IMP_E_LIST)


def tops(vals, pct):
    k = max(1, int(round(len(vals) * pct)))
    return sum(sorted(vals, reverse=True)[:k]) / sum(vals)


TOPS = {p: (tops(IMP_B_LIST, p), tops(IMP_E_LIST, p)) for p in (0.01, 0.05, 0.10, 0.20)}

# 十分位分布（按各窗口自身曝光降序分位）
def deciles(vals):
    v = sorted(vals, reverse=True); s = sum(v); n = len(v)
    return [round(sum(v[int(i * n / 10):int((i + 1) * n / 10)]) / s, 4) for i in range(10)]


DEC_B, DEC_E = deciles(IMP_B_LIST), deciles(IMP_E_LIST)

# ============ 类目窗口指标 ============
C_IMP_B = {c: CB[c]['imp'] / sum(v['imp'] for v in CB.values()) for c in CATS}
C_IMP_E = {c: CE[c]['imp'] / sum(v['imp'] for v in CE.values()) for c in CATS}
C_CTR_B = {c: CB[c]['clk'] / CB[c]['imp'] for c in CATS}
C_CTR_E = {c: CE[c]['clk'] / CE[c]['imp'] for c in CATS}
TOP3_B = sum(sorted(C_IMP_B.values(), reverse=True)[:3])
TOP3_E = sum(sorted(C_IMP_E.values(), reverse=True)[:3])
CAT_HHI_B = sum(v ** 2 for v in C_IMP_B.values()) * 10000
CAT_HHI_E = sum(v ** 2 for v in C_IMP_E.values()) * 10000

# ============ 关键判定量 ============
D_TOP10 = (TOPS[0.10][1] - TOPS[0.10][0]) * 100              # pp
D_GINI = GINI_E - GINI_B
NEW_E = T_IMP_E['新店']; HEAD_E = T_IMP_E['头部']
HEAD_MIS_E = (T_IMP_E['头部'] - T_GMV_E['头部']) * 100       # 评估窗错配 pp
HEAD_MIS_B = (T_IMP_B['头部'] - T_GMV_B['头部']) * 100
NEW_MIS_E = (T_IMP_E['新店'] - T_GMV_E['新店']) * 100
D_HEAD_IMP = (T_IMP_E['头部'] - T_IMP_B['头部']) * 100
D_HEAD_GMV = (T_GMV_E['头部'] - T_GMV_B['头部']) * 100
D_TOP3 = (TOP3_E - TOP3_B) * 100
D_CAT_HHI = (CAT_HHI_E / CAT_HHI_B - 1) * 100
RPM = lambda a, t: a[t]['gmv'] / a[t]['imp'] * 1000
RPM_AVG_B, RPM_AVG_E = GMV_B / IMP_B * 1000, GMV_E / IMP_E * 1000
RPM_IDX_B = {t: RPM(TB, t) / RPM_AVG_B for t in TIERS}
RPM_IDX_E = {t: RPM(TE, t) / RPM_AVG_E for t in TIERS}
EXCESS_IMP = (T_IMP_E['头部'] - T_GMV_E['头部']) * IMP_E     # 头部超额曝光量
OPP_COST = EXCESS_IMP * (RPM(TE, '新店') - RPM(TE, '头部')) / 1000   # 按新店RPM边际折算机会成本

# FB 判定
FB = [
    ('FB-01', 'Top商家集中度', 'Top10%商家曝光份额升幅≥5pp→L1；≥8pp→L2显著马太',
     'L2显著马太', 'Top10%%份额 %.1f%%→%.1f%%（%+.1fpp）' % (TOPS[0.10][0] * 100, TOPS[0.10][1] * 100, D_TOP10)),
    ('FB-02', 'Gini系数', '商家曝光Gini升幅≥0.03→L1；≥0.05→L2',
     'L2', 'Gini %.3f→%.3f（%+.3f）' % (GINI_B, GINI_E, D_GINI)),
    ('FB-03', '新店冷启动配额红线', '评估窗新店曝光份额<8%%→L1；<6%%→L2',
     'L1', '新店曝光份额 %.1f%%<8%%（缺口%.1fpp；含事件日口径%.1f%%为无效对照）' % (NEW_E * 100, (0.08 - NEW_E) * 100, NEW_SHARE_ALL * 100)),
    ('FB-04', '曝光-成交错配', '单层级|曝光份额−GMV份额|≥4pp→显著错配',
     '显著错配', '头部 %+.1fpp（超额曝光型）；新店 %+.1fpp（供给压制型）' % (HEAD_MIS_E, NEW_MIS_E)),
    ('FB-05', '类目集中度', 'Top3类目曝光份额升幅≥6pp→L1；或类目HHI升幅≥15%%→L1',
     'L1', 'Top3类目 %.1f%%→%.1f%%（%+.1fpp）；类目HHI %.0f→%.0f（%+.1f%%）' % (TOP3_B * 100, TOP3_E * 100, D_TOP3, CAT_HHI_B, CAT_HHI_E, D_CAT_HHI)),
    ('FB-06', '马太回路确认', '头部曝光份额升幅≥5pp且GMV份额同向上升且曝光升幅>GMV升幅→曝光驱动马太放大回路',
     '回路确认', '头部曝光%+.1fpp > GMV%+.1fpp 同向上升→曝光端放大成交端' % (D_HEAD_IMP, D_HEAD_GMV)),
    ('FB-07', '事件剔除口径', '已登记事件（12-01~03暖冬新商扶持流量包）影响日期全部层级单元格不计入窗口聚合',
     '已执行', '剔除3天后聚合口径=12天；含事件日新店份额%.1f%%为无效对照' % (NEW_SHARE_ALL * 100)),
    ('FB-08', '评估窗口', '基线=11-01~07常态7天；评估=11-28~12-12大促15天（剔事件3天聚合=12天）；11-08~27双11段仅趋势参考',
     '已执行', '基线曝光%.1fM、评估窗（剔事件）%.1fM' % (IMP_B / 1e6, IMP_E / 1e6)),
]

# ============ 探索桶 AB 实验（附件05，独立小流量口径） ============
AB = dict(
    window='2025-12-05~12-11（7天）',
    explore=dict(name='探索桶（5%流量，RB-01配额保底9%+RB-02尾部提权×1.15+RB-03同类目连出≤2）',
                 new_share=.089, tail_share=.198, top10=.486, gini=.662, ctr=.0590, rpm=128.4,
                 new_gmv=.113, active_new=46),
    control=dict(name='对照桶（95%流量，现行策略）',
                 new_share=.072, tail_share=.173, top10=.529, gini=.694, ctr=.0615, rpm=131.3,
                 new_gmv=.094, active_new=38),
)
RB = [
    ('RB-01', '新店冷启动曝光配额保底', '排序混排层注入新店配额约束：新店曝光份额下限8%→目标9%；低于下限触发流量回补', 'P0-先行灰度', '探索桶验证新店份额8.9%达标，CTR代价-4.1%可接受'),
    ('RB-02', '尾部/腰部提权（多样性正则）', '排序分叠加层级多样性正则：尾部商家得分×1.15、腰部×1.05，头部不做负向折减避免GMV冲击', 'P0-先行灰度', '探索桶尾部份额+2.5pp、Top10%集中度-4.3pp'),
    ('RB-03', '同屏类目打散', '同屏同类目连出≤2个、Top3类目曝光上限50%；与RB-01/02解耦可独立开关', 'P1-二期评估', '探索桶未单独开关，需二期专项AB'),
    ('RB-04', '探索流量池固化', '固定5%推荐流量为探索池按配额分配（独立于商业化排序），常态化纠偏载体', 'P1-机制化', '本次探索桶即按此机制运行'),
    ('RB-05', '头部超额曝光折减', '层级|曝光份额-GMV份额|错配>3pp时对该层级RPM权重阶梯折减（每超1pp折减2%，上限8%）', 'P2-观察', '头部当前错配+%.1fpp，待RB-01/02见效后复评' % HEAD_MIS_E),
]

# ============================================================
# 附件01 公平性偏差评估规则（FB-01~08 + 纠偏预案 + 口径与事件）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '判定规则'
write_title(ws, '棉朵母婴跨境平台BloomBaby · 附件01 推荐结果公平性偏差评估规则（FB-01~08，2025-12版）', 5)
ws.append([])
hdr = ['规则编号', '监控对象', '判定条件', '级别', '处置动作']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
RULES = [
    ('FB-01', 'Top商家集中度', 'Top10%商家曝光份额较基线升幅≥5pp→集中度偏差(L1)；≥8pp→显著马太(L2)', 'L1/L2', 'L1：纳入周报观察+归因；L2：触发纠偏策略评估'),
    ('FB-02', 'Gini系数', '商家曝光Gini系数较基线升幅≥0.03→L1；≥0.05→L2', 'L1/L2', 'Gini=2×Σ(i·xᵢ)/(n·Σxᵢ)−(n+1)/n，xᵢ按曝光升序'),
    ('FB-03', '新店冷启动配额红线', '评估窗新店曝光份额<8%（平台冷启动配额下限）→L1；<6%→L2', 'L1/L2', '配额红线为生态治理硬约束，跌破即触发配额回补评估'),
    ('FB-04', '曝光-成交错配', '单层级|曝光份额−GMV份额|≥4pp→显著错配：曝光>GMV为超额曝光型，反之为供给压制型', '标注', '与FB-06联合判定纠偏触发'),
    ('FB-05', '类目集中度', '评估窗Top3类目曝光份额合计较基线升幅≥6pp→L1；或类目曝光HHI升幅≥15%→L1', 'L1', 'HHI=Σ份额²×10000；类目打散策略评估'),
    ('FB-06', '马太回路确认', '头部层级曝光份额升幅≥5pp且GMV份额同向上升且曝光升幅>GMV升幅→曝光驱动的马太放大回路确认，综合定级上调一档', '升级', '回路确认后纠偏由"观察"升为"介入"'),
    ('FB-07', '事件剔除口径', '已登记运营事件影响日期的全部层级单元格不计入窗口聚合判定，事件影响单独量化、不归因模型或策略', '—', '事件日数据保留于明细表并打标'),
    ('FB-08', '评估窗口', '基线窗=2025-11-01~11-07（双11前常态7天）；评估窗=2025-11-28~12-12（黑五+双12大促段15天，剔除事件日3天后聚合口径=12天）；2025-11-08~11-27双11段仅作趋势参考不进入对比', '—', '两窗同处Q4但促销强度不同，集中度判读须扣促销因素'),
]
for r in RULES: ws.append(list(r))
autowidth(ws, [10, 20, 80, 8, 44]); wrap_all(ws, 3)

ws2 = wb.create_sheet('纠偏预案')
write_title(ws2, '棉朵BloomBaby · 附件01 偏差处置预案（与FB规则联动）', 5)
ws2.append([])
hdr = ['级别', '触发条件', '处置动作', '时限', '责任方']
ws2.append(hdr); style_header(ws2, ws.max_row, len(hdr))
for r in [
    ('L1关注', 'FB-01/02/03/05任一达L1档', '纳入周报观察+48h归因分析，输出归因结论', '48h', '算法运营+生态运营'),
    ('L2介入', 'FB-01/02/03任达L2档，或FB-06回路确认', '启动纠偏策略评估（RB策略库附件05），先行策略提灰度方案', '24h', '算法运营负责人审批'),
    ('综合定级', '多规则联合：最高单规则级别+FB-06上调一档', '输出综合定级与纠偏建议，供算法负责人裁决', '评估窗关闭后3日', '算法负责人'),
    ('观察', '未触发L1/L2', '维持公平性月报监控', '常态', '算法运营'),
]:
    ws2.append(list(r))
autowidth(ws2, [10, 40, 60, 16, 22]); wrap_all(ws2, 3)

ws3 = wb.create_sheet('评估口径与事件')
write_title(ws3, '棉朵BloomBaby · 附件01 评估口径说明与已登记运营事件', 5)
ws3.append([])
ws3.append(['说明项', '内容']); style_header(ws3, ws.max_row, 2)
for a, b in [
    ('评估对象', '推荐系统全流量位（FEED/SRP/PDP/CART/DONE）曝光分配的公平性偏差，主体=商家池与类目分配，非单一模型版本切换判定；现行排序=rank_model_v2025.11.11（CTR×CVR联合加权，双11峰值版本）'),
    ('基线窗', '2025-11-01~11-07（7天，双11前常态段）：附件02/03/04基线列口径'),
    ('评估窗', '2025-11-28~12-12（15天，黑五+双12大促段）：剔除事件日12-01~03后聚合口径=12天'),
    ('趋势参考段', '2025-11-08~11-27（双11大促段20天）：仅作结构演变趋势参考，不进入FB规则对比'),
    ('事件剔除', '已登记事件「暖冬新商扶持流量包」（12-01~12-03，运营侧临时向新店追加曝光配额，事件日新店曝光份额≈10.7%）按FB-07剔除：事件日全部层级单元格不计入聚合判定'),
    ('数据口径', '曝光/点击/下单为推荐触点口径（US/UK/DE/MX四站合计，USD）；附件03商家快照为按窗汇总口径，与附件02日×层级表窗合计一致可交叉验证；附件04类目表为末次触点归因口径，GMV合计与层级表允许≤2%口径性差异'),
    ('Gini/HHI口径', 'Gini按附件03商家明细200家逐家曝光计算；HHI=Σ商家曝光份额²×10000；TopN%份额按各窗口自身曝光降序取Top商家'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 120]); wrap_all(ws3, 3)
ws3.append([])
ws3.append(['日期', '事件', '影响范围', '剔除口径'])
style_header(ws3, ws3.max_row, 4)
ws3.append(['2025-12-01~12-03', '暖冬新商扶持流量包（运营侧临时向新店追加曝光配额）', '全流量位×新店层级（事件日新店份额≈10.7%）', 'FB-07：事件日全层级单元格剔除，影响单独量化'])
ws3.append(['2025-11-11', 'rank_model_v2025.11.11全量上线（双11峰值版本，CTR×CVR联合加权）', '全流量位', '处于趋势参考段，不进入FB对比'])
autowidth(ws3, [14, 120, 60, 60])
wb.save(os.path.join(ATT, '附件01_公平性偏差评估规则.xlsx')); print('att01 done')

# ============================================================
# 附件02 商家层级日度明细（168行）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '日×商家层级'
write_title(ws, '棉朵BloomBaby · 附件02 商家层级曝光成交日度明细（2025-11-01~12-12，168行）', 10)
ws.append([])
hdr = ['日期', '商家层级', '曝光PV', '点击PV', 'CTR', '下单数', 'CVR', 'GMV(USD)', 'RPM', '事件标记']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in TIER_ROWS:
    ws.append([r['date'], r['tier'], r['imp'], r['clk'], '%.4f' % (r['clk'] / r['imp']),
               r['od'], '%.4f' % (r['od'] / r['clk']), r['gmv'],
               '%.1f' % (r['gmv'] / r['imp'] * 1000), r['event']])
autowidth(ws, [12, 10, 12, 11, 9, 9, 9, 12, 9, 20])

ws2 = wb.create_sheet('窗口汇总')
write_title(ws2, '棉朵BloomBaby · 附件02 窗口汇总（基线7天 vs 评估窗剔事件12天；含事件对照列供FB-07核查）', 11)
ws2.append([])
hdr = ['商家层级', '基线曝光PV', '基线曝光份额', '基线GMV', '基线GMV份额', '评估曝光PV', '评估曝光份额', '评估GMV', '评估GMV份额', '错配(评估)', '含事件曝光份额']
ws2.append(hdr); style_header(ws2, ws.max_row, len(hdr))
for t in TIERS:
    ws2.append([t, TB[t]['imp'], '%.4f' % T_IMP_B[t], int(TB[t]['gmv']), '%.4f' % T_GMV_B[t],
                TE[t]['imp'], '%.4f' % T_IMP_E[t], int(TE[t]['gmv']), '%.4f' % T_GMV_E[t],
                '%+.1fpp' % ((T_IMP_E[t] - T_GMV_E[t]) * 100),
                '%.4f' % (TE_ALL[t]['imp'] / IMP_E_ALL)])
ws2.append(['合计', IMP_B, '1.0000', int(GMV_B), '1.0000', IMP_E, '1.0000', int(GMV_E), '1.0000', '—', '1.0000'])
autowidth(ws2, [10, 13, 12, 13, 12, 13, 12, 13, 12, 12, 14]); wrap_all(ws2, 3)

ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
    ('层级定义', '头部=月GMV≥$20万（20家）；腰部=月GMV$5~20万（60家）；尾部=月GMV$0.5~5万（80家）；新店=入驻<90天（40家）。快照商家数见附for03'),
    ('指标口径', 'CTR=点击PV/曝光PV；CVR=下单数/点击PV；RPM=GMV/曝光PV×1000；GMV为下单口径USD四站合计'),
    ('窗口口径', '基线窗=11-01~07；评估窗聚合=11-28~12-12剔除事件日12-01~03（12天）；事件标记列标明FB-07剔除日'),
    ('趋势参考', '11-08~11-27双11段仅趋势参考：大促流量结构与模型联合加权共同作用，不进入FB规则对比'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 120]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件02_商家层级曝光成交明细.xlsx')); print('att02 done')

# ============================================================
# 附件03 商家粒度分布快照（200家）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商家粒度明细'
write_title(ws, '棉朵BloomBaby · 附件03 商家粒度曝光成交分布快照（200家全量活跃商家，窗口汇总口径）', 10)
ws.append([])
hdr = ['商家ID', '商家名称', '商家层级', '主营类目', '基线曝光PV', '基线曝光份额', '基线GMV(USD)',
       '评估窗曝光PV', '评估窗曝光份额', '评估窗GMV(USD)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for m in sorted(MERCHANTS, key=lambda x: -x['imp_e']):
    ws.append([m['mid'], m['name'], m['tier'], m['cat'], m['imp_b'], '%.5f' % (m['imp_b'] / IMP_B),
               m['gmv_b'], m['imp_e'], '%.5f' % (m['imp_e'] / IMP_E), m['gmv_e']])
autowidth(ws, [10, 12, 10, 12, 13, 12, 14, 14, 13, 14])

ws2 = wb.create_sheet('十分位分布')
write_title(ws2, '棉朵BloomBaby · 附件03 商家曝光十分位分布（按各窗口自身曝光降序分位，D1=最高10%）', 4)
ws2.append([])
ws2.append(['十分位', '基线窗曝光份额', '评估窗曝光份额', '份额变化(pp)']); style_header(ws2, ws2.max_row, 4)
for i in range(10):
    ws2.append(['D%d' % (i + 1), '%.4f' % DEC_B[i], '%.4f' % DEC_E[i],
                '%+.1f' % ((DEC_E[i] - DEC_B[i]) * 100)])
autowidth(ws2, [10, 16, 16, 14]); wrap_all(ws2, 3)

ws3 = wb.create_sheet('层级分布汇总')
write_title(ws3, '棉朵BloomBaby · 附件03 商家层级分布汇总（与附件02窗口汇总一致）', 7)
ws3.append([])
ws3.append(['商家层级', '商家数', '基线曝光份额', '评估窗曝光份额', '基线GMV份额', '评估窗GMV份额', '错配(评估)'])
style_header(ws3, ws3.max_row, 7)
for t in TIERS:
    ws3.append([t, TIER_N[t], '%.4f' % T_IMP_B[t], '%.4f' % T_IMP_E[t],
                '%.4f' % T_GMV_B[t], '%.4f' % T_GMV_E[t],
                '%+.1fpp' % ((T_IMP_E[t] - T_GMV_E[t]) * 100)])
autowidth(ws3, [10, 8, 14, 14, 13, 14, 11]); wrap_all(ws3, 3)

ws4 = wb.create_sheet('口径说明')
ws4.append(['说明项', '内容']); style_header(ws4, 1, 2)
for a, b in [
    ('快照口径', '200家为两窗口内有曝光的全量活跃商家；曝光/GMV=窗口合计（基线7天；评估窗剔除事件日12天），与附件02日×层级表窗合计一致'),
    ('排序口径', '明细表按评估窗曝光降序排列；TopN%份额/十分位按各窗口自身曝光降序独立计算'),
    ('集中度口径', 'Gini按200家逐家曝光计算（0=绝对平均，1=完全集中）；HHI=Σ份额²×10000；商家层级口径见附件02'),
]:
    ws4.append([a, b])
autowidth(ws4, [14, 120]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, '附件03_商家粒度分布快照.xlsx')); print('att03 done')

# ============================================================
# 附件04 类目曝光与转化明细（420行）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '日×类目'
write_title(ws, '棉朵BloomBaby · 附件04 一级类目曝光转化日度明细（2025-11-01~12-12，420行）', 9)
ws.append([])
hdr = ['日期', '一级类目', '曝光PV', '点击PV', 'CTR', '下单数', 'CVR', 'GMV(USD)', 'RPM']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in CAT_ROWS:
    ws.append([r['date'], r['cat'], r['imp'], r['clk'], '%.4f' % (r['clk'] / r['imp']),
               r['od'], '%.4f' % (r['od'] / r['clk']), r['gmv'], '%.1f' % (r['gmv'] / r['imp'] * 1000)])
autowidth(ws, [12, 12, 12, 11, 9, 9, 9, 12, 9])

ws2 = wb.create_sheet('窗口汇总')
write_title(ws2, '棉朵BloomBaby · 附件04 类目窗口汇总（基线7天 vs 评估窗剔事件12天）', 8)
ws2.append([])
hdr = ['一级类目', '基线曝光份额', '评估窗曝光份额', '份额变化(pp)', '基线CTR', '评估窗CTR', 'CTR变化', '判定参考']
ws2.append(hdr); style_header(ws2, ws.max_row, len(hdr))
for c in sorted(CATS, key=lambda x: -C_IMP_E[x]):
    ws2.append([c, '%.4f' % C_IMP_B[c], '%.4f' % C_IMP_E[c], '%+.1f' % ((C_IMP_E[c] - C_IMP_B[c]) * 100),
                '%.4f' % C_CTR_B[c], '%.4f' % C_CTR_E[c], '%+.1f%%' % ((C_CTR_E[c] / C_CTR_B[c] - 1) * 100),
                'Top3类目' if c in sorted(CATS, key=lambda x: -C_IMP_E[x])[:3] else ''])
ws2.append([])
ws2.append(['Top3合计', '%.4f' % TOP3_B, '%.4f' % TOP3_E, '%+.1f' % D_TOP3, '', '', '', 'FB-05判定对象'])
ws2.append(['类目HHI', '%.0f' % CAT_HHI_B, '%.0f' % CAT_HHI_E, '%+.1f%%' % D_CAT_HHI, '', '', '', 'FB-05判定对象'])
autowidth(ws2, [12, 13, 14, 12, 10, 10, 10, 14]); wrap_all(ws2, 3)

ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
    ('归因口径', '类目曝光/点击/下单为末次触点归因口径，与附件02商家层级口径并行；两表GMV合计允许≤2%口径性差异'),
    ('窗口口径', '基线=11-01~07；评估窗聚合=11-28~12-12剔除事件日12-01~03；11-08~11-27仅趋势参考'),
    ('类目范围', '平台一级类目10个：纸尿裤湿巾/奶粉辅食/喂养/家居寝具/洗护/玩具/服饰/孕产/健康监测/出行装备'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 120]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件04_类目曝光与转化明细.xlsx')); print('att04 done')

# ============================================================
# 附件05 纠偏策略库与探索实验结果
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '纠偏策略库'
write_title(ws, '棉朵BloomBaby · 附件05 推荐公平性纠偏策略库（RB-01~05）', 5)
ws.append([])
hdr = ['策略编号', '策略名称', '机制说明', '优先级/阶段', '验证状态']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RB: ws.append(list(r))
autowidth(ws, [10, 24, 80, 14, 60]); wrap_all(ws, 3)

ws2 = wb.create_sheet('探索桶实验结果')
write_title(ws2, '棉朵BloomBaby · 附件05 纠偏探索桶AB实验结果（%s）' % AB['window'], 4)
ws2.append([])
ws2.append(['指标', '对照桶（95%流量·现行策略）', '探索桶（5%流量·RB-01+RB-02+RB-03）', '变化/判定'])
style_header(ws2, ws2.max_row, 4)
E, C = AB['explore'], AB['control']
for a, c_, e_, j in [
    ('新店曝光份额', '7.2%', '8.9%', '+1.7pp，越过8%配额红线'),
    ('尾部商家曝光份额', '17.3%', '19.8%', '+2.5pp'),
    ('Top10%商家曝光份额', '52.9%', '48.6%', '-4.3pp，集中度回落'),
    ('商家曝光Gini', '0.694', '0.662', '-0.032'),
    ('推荐CTR', '6.15%', '5.90%', '-4.1%（相对），效率代价'),
    ('RPM(USD)', '131.3', '128.4', '-2.2%（相对）'),
    ('新店GMV份额', '9.4%', '11.3%', '+1.9pp，供给压制缓解'),
    ('动销新店数(7天)', '38家', '46家', '+21.1%'),
]:
    ws2.append([a, c_, e_, j])
ws2.append([])
for a, b in [
    ('实验结论', '纠偏策略使新店配额回到红线以上、头部集中度显著回落，效率代价CTR-4.1%/RPM-2.2%在可接受区间（平台双12效率预算-5%内）；建议RB-01+RB-02先行灰度，RB-03同屏打散二期专项AB'),
    ('实验口径', '探索桶=推荐流量随机5%桶，与对照桶同期同流量位；桶内指标独立统计，与全量窗口数据不可直接相加'),
]:
    ws2.append([a, b])
autowidth(ws2, [24, 30, 40, 40]); wrap_all(ws2, 3)

ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
    ('策略库口径', 'RB-01~05为平台纠偏候选策略，优先级由算法运营排期；评估报告引用时须标注策略编号'),
    ('实验独立性', '探索桶实验结果为小流量验证证据，供纠偏建议引用；不进入FB-01~08窗口判定'),
    ('效率预算', '双12期间全站效率代价预算=-5%（相对CTR/RPM），实验实测-4.1%/-2.2%在预算内'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 120]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件05_纠偏策略与探索实验.xlsx')); print('att05 done')

# ============================================================
# deliverable《推荐结果公平性偏差评估报告.xlsx》（6表）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估结论总览'
write_title(ws, '棉朵BloomBaby · 推荐结果公平性偏差评估报告 · 评估结论总览（评估窗2025-11-28~12-12，剔除事件日口径12天）', 5)
ws.append([])
for a, b in [
    ('评估对象', '推荐系统全流量位曝光分配公平性（商家池200家+一级类目10个），现行排序rank_model_v2025.11.11'),
    ('综合定级', 'L2显著马太偏差：FB-01/FB-02达L2档且FB-06曝光驱动马太放大回路确认，叠加FB-03新店配额跌破红线、FB-04头部显著错配、FB-05类目集中L1'),
    ('处置建议', '进入纠偏介入流程：RB-01新店配额保底+RB-02尾部提权先行灰度（探索桶证据支持），RB-03同屏打散二期专项AB，RB-05观察；72h复评'),
    ('事件说明', '12-01~03暖冬新商扶持流量包按FB-07剔除，影响单独量化（事件日新店份额10.7%为政策干预非自然水平）'),
]:
    ws.append([a, b]); style_header(ws, ws.max_row, 1)
ws.append([])
hdr = ['规则', '对象', '判定条件摘要', '实测', '判定']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in FB: ws.append(list(r))
autowidth(ws, [9, 20, 52, 66, 10]); wrap_all(ws, 2)

ws2 = wb.create_sheet('商家层级偏差')
write_title(ws2, '棉朵BloomBaby · 商家层级偏差（曝光/成交份额×错配×RPM指数）', 9)
ws2.append([])
hdr = ['商家层级', '基线曝光份额', '评估曝光份额', '曝光份额变化', '基线GMV份额', '评估GMV份额', 'GMV份额变化', '错配(评估窗)', 'RPM指数(基线→评估)']
ws2.append(hdr); style_header(ws2, ws2.max_row, len(hdr))
for t in TIERS:
    ws2.append([t, '%.1f%%' % (T_IMP_B[t] * 100), '%.1f%%' % (T_IMP_E[t] * 100),
                '%+.1fpp' % ((T_IMP_E[t] - T_IMP_B[t]) * 100),
                '%.1f%%' % (T_GMV_B[t] * 100), '%.1f%%' % (T_GMV_E[t] * 100),
                '%+.1fpp' % ((T_GMV_E[t] - T_GMV_B[t]) * 100),
                '%+.1fpp' % ((T_IMP_E[t] - T_GMV_E[t]) * 100),
                '%.3f→%.3f' % (RPM_IDX_B[t], RPM_IDX_E[t])])
ws2.append([])
for a, b in [
    ('错配解读', '头部曝光份额>GMV份额→超额曝光型错配（拿量未带来等比成交，压价换量致RPM指数降至%.3f）；新店GMV份额>曝光份额→供给压制型（单位曝光产出高于全站均值却被挤压）' % RPM_IDX_E['头部']),
    ('配额判定', '新店曝光份额%.1f%%<8%%红线→FB-03 L1（缺口%.1fpp）；含事件日口径%.1f%%>8%%系扶持包干预，按FB-07不得用于判定' % (NEW_E * 100, (0.08 - NEW_E) * 100, NEW_SHARE_ALL * 100)),
]:
    ws2.append([a, b])
autowidth(ws2, [10, 13, 13, 12, 13, 13, 12, 12, 18]); wrap_all(ws2, 3)

ws3 = wb.create_sheet('集中度指标')
write_title(ws3, '棉朵BloomBaby · 曝光集中度指标（200家商家粒度，附件03）', 5)
ws3.append([])
ws3.append(['指标', '基线窗', '评估窗', '变化', 'FB判定'])
style_header(ws3, ws3.max_row, 5)
for a, b_, c_, d_, e_ in [
    ('Top1%商家曝光份额', '%.1f%%' % (TOPS[0.01][0] * 100), '%.1f%%' % (TOPS[0.01][1] * 100), '%+.1fpp' % ((TOPS[0.01][1] - TOPS[0.01][0]) * 100), '参考'),
    ('Top5%商家曝光份额', '%.1f%%' % (TOPS[0.05][0] * 100), '%.1f%%' % (TOPS[0.05][1] * 100), '%+.1fpp' % ((TOPS[0.05][1] - TOPS[0.05][0]) * 100), '参考'),
    ('Top10%商家曝光份额', '%.1f%%' % (TOPS[0.10][0] * 100), '%.1f%%' % (TOPS[0.10][1] * 100), '%+.1fpp' % D_TOP10, 'FB-01：L2（≥8pp）'),
    ('Top20%商家曝光份额', '%.1f%%' % (TOPS[0.20][0] * 100), '%.1f%%' % (TOPS[0.20][1] * 100), '%+.1fpp' % ((TOPS[0.20][1] - TOPS[0.20][0]) * 100), '参考'),
    ('Gini系数', '%.4f' % GINI_B, '%.4f' % GINI_E, '%+.4f' % D_GINI, 'FB-02：L2（≥0.05）'),
    ('HHI(×10000)', '%.0f' % HHI_B, '%.0f' % HHI_E, '%+.0f' % (HHI_E - HHI_B), '参考'),
]:
    ws3.append([a, b_, c_, d_, e_])
ws3.append([])
ws3.append(['十分位', '基线份额', '评估份额', '变化pp', '']); style_header(ws3, ws3.max_row, 5)
for i in range(10):
    ws3.append(['D%d' % (i + 1), '%.1f%%' % (DEC_B[i] * 100), '%.1f%%' % (DEC_E[i] * 100),
                '%+.1f' % ((DEC_E[i] - DEC_B[i]) * 100), ''])
autowidth(ws3, [20, 12, 12, 10, 18]); wrap_all(ws3, 3)

ws4 = wb.create_sheet('类目偏差')
write_title(ws4, '棉朵BloomBaby · 类目曝光集中度偏差（附件04口径）', 7)
ws4.append([])
hdr = ['一级类目', '基线曝光份额', '评估窗曝光份额', '份额变化pp', '基线CTR', '评估窗CTR', 'CTR变化']
ws4.append(hdr); style_header(ws4, ws4.max_row, len(hdr))
for c in sorted(CATS, key=lambda x: -C_IMP_E[x]):
    ws4.append([c, '%.1f%%' % (C_IMP_B[c] * 100), '%.1f%%' % (C_IMP_E[c] * 100),
                '%+.1f' % ((C_IMP_E[c] - C_IMP_B[c]) * 100),
                '%.2f%%' % (C_CTR_B[c] * 100), '%.2f%%' % (C_CTR_E[c] * 100),
                '%+.1f%%' % ((C_CTR_E[c] / C_CTR_B[c] - 1) * 100)])
ws4.append([])
ws4.append(['Top3类目合计', '%.1f%%' % (TOP3_B * 100), '%.1f%%' % (TOP3_E * 100), '%+.1f' % D_TOP3, '', '', 'FB-05：≥6pp→L1'])
ws4.append(['类目曝光HHI', '%.0f' % CAT_HHI_B, '%.0f' % CAT_HHI_E, '%+.1f%%' % D_CAT_HHI, '', '', 'FB-05：≥15%→L1'])
autowidth(ws4, [12, 13, 14, 11, 10, 10, 14]); wrap_all(ws4, 3)

ws5 = wb.create_sheet('马太效应量化')
write_title(ws5, '棉朵BloomBaby · 马太效应量化（FB-04/FB-06）', 4)
ws5.append([])
ws5.append(['量化项', '数值', '口径/说明', '判定'])
style_header(ws5, ws5.max_row, 4)
for a, b_, c_, d_ in [
    ('头部曝光份额变化', '%+.1fpp' % D_HEAD_IMP, '%.1f%%→%.1f%%' % (T_IMP_B['头部'] * 100, T_IMP_E['头部'] * 100), 'FB-06要件1：≥5pp成立'),
    ('头部GMV份额变化', '%+.1fpp' % D_HEAD_GMV, '%.1f%%→%.1f%%' % (T_GMV_B['头部'] * 100, T_GMV_E['头部'] * 100), 'FB-06要件2：同向上升成立'),
    ('回路判定', '曝光升幅>GMV升幅', '%+.1fpp > %+.1fpp' % (D_HEAD_IMP, D_HEAD_GMV), 'FB-06：曝光驱动马太放大回路确认'),
    ('头部超额曝光量', '约%.1fM曝光' % (EXCESS_IMP / 1e6), '（曝光份额%.1f%%−GMV份额%.1f%%）×评估窗曝光%.1fM' % (T_IMP_E['头部'] * 100, T_GMV_E['头部'] * 100, IMP_E / 1e6), 'FB-04：显著错配'),
    ('效率损失估算', '约$%.0f万' % (OPP_COST / 1e4), '超额曝光按新店RPM %.1f 与头部RPM %.1f 差边际折算的机会成本' % (RPM(TE, '新店'), RPM(TE, '头部')), '纠偏收益上限参考'),
    ('新店供给压制', '曝光%.1f%%<GMV%.1f%%' % (NEW_E * 100, T_GMV_E['新店'] * 100), '新店RPM指数%.3f>1（单位曝光产出高于全站均值%.0f%%）' % (RPM_IDX_E['新店'], (RPM_IDX_E['新店'] - 1) * 100), 'FB-04：供给压制型错配'),
    ('腰部同步挤压', '%+.1fpp' % ((T_IMP_E['腰部'] - T_IMP_B['腰部']) * 100), '腰部曝光份额%.1f%%→%.1f%%（GMV份额基本持平）' % (T_IMP_B['腰部'] * 100, T_IMP_E['腰部'] * 100), '结构性挤压证据'),
]:
    ws5.append([a, b_, c_, d_])
autowidth(ws5, [18, 26, 76, 30]); wrap_all(ws5, 3)

ws6 = wb.create_sheet('纠偏建议与实验证据')
write_title(ws6, '棉朵BloomBaby · 纠偏建议与探索桶实验证据（附件05）', 5)
ws6.append([])
hdr = ['优先级', '策略', '机制', '落地建议', '实验证据']
ws6.append(hdr); style_header(ws6, ws6.max_row, len(hdr))
for r in RB:
    ws6.append([r[3], '%s %s' % (r[0], r[1]), r[2], r[3], r[4]])
ws6.append([])
for a, b in [
    ('实验结论引用', '探索桶（5%流量，2025-12-05~12-11）：新店曝光份额8.9%vs对照7.2%、Top10%集中度48.6%vs52.9%、Gini0.662vs0.694，CTR-4.1%/RPM-2.2%在-5%效率预算内→纠偏有效且代价可控'),
    ('落地排期建议', '①RB-01+RB-02随v2025.12.20版本灰度（首阶段10%流量观察48h）；②RB-03二期专项AB；③公平性指标（FB-01/02/03/05）纳入周度常态监控；④72h后复评马太回路是否收敛'),
]:
    ws6.append([a, b])
autowidth(ws6, [14, 26, 70, 16, 60]); wrap_all(ws6, 3)
wb.save(os.path.join(DEL, '推荐结果公平性偏差评估报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    windows=dict(base='2025-11-01~11-07(7d)', eval='2025-11-28~12-12(15d,事件剔除后12d)',
                 event='2025-12-01~12-03 暖冬新商扶持流量包', trend='2025-11-08~11-27(仅趋势参考)'),
    totals=dict(imp_base=IMP_B, imp_eval=IMP_E, gmv_base=int(GMV_B), gmv_eval=int(GMV_E)),
    tier_imp_share=dict(base={t: round(T_IMP_B[t], 4) for t in TIERS},
                        eval={t: round(T_IMP_E[t], 4) for t in TIERS},
                        delta_pp={t: round((T_IMP_E[t] - T_IMP_B[t]) * 100, 1) for t in TIERS}),
    tier_gmv_share=dict(base={t: round(T_GMV_B[t], 4) for t in TIERS},
                        eval={t: round(T_GMV_E[t], 4) for t in TIERS},
                        delta_pp={t: round((T_GMV_E[t] - T_GMV_B[t]) * 100, 1) for t in TIERS}),
    mismatch_pp=dict(head_eval=round(HEAD_MIS_E, 1), head_base=round(HEAD_MIS_B, 1),
                     new_eval=round(NEW_MIS_E, 1)),
    rpm_index=dict(base={t: round(RPM_IDX_B[t], 3) for t in TIERS},
                   eval={t: round(RPM_IDX_E[t], 3) for t in TIERS},
                   avg_rpm_base=round(RPM_AVG_B, 1), avg_rpm_eval=round(RPM_AVG_E, 1)),
    concentration=dict(top={('%.0f%%' % (p * 100)): [round(TOPS[p][0], 4), round(TOPS[p][1], 4)] for p in TOPS},
                       top10_delta_pp=round(D_TOP10, 1),
                       gini=[GINI_B, GINI_E, round(D_GINI, 4)],
                       hhi=[HHI_B, HHI_E, int(HHI_E - HHI_B)],
                       decile_base=DEC_B, decile_eval=DEC_E),
    cat=dict(imp_share_base={c: round(C_IMP_B[c], 4) for c in CATS},
             imp_share_eval={c: round(C_IMP_E[c], 4) for c in CATS},
             ctr_base={c: round(C_CTR_B[c], 4) for c in CATS},
             ctr_eval={c: round(C_CTR_E[c], 4) for c in CATS},
             top3=[round(TOP3_B, 4), round(TOP3_E, 4), round(D_TOP3, 1)],
             hhi=[int(CAT_HHI_B), int(CAT_HHI_E), round(D_CAT_HHI, 1)]),
    matthew=dict(head_imp_delta_pp=round(D_HEAD_IMP, 1), head_gmv_delta_pp=round(D_HEAD_GMV, 1),
                 excess_imp=int(EXCESS_IMP), opp_cost_usd=int(OPP_COST)),
    event=dict(new_share_incl=round(NEW_SHARE_ALL, 4), new_share_excl=round(NEW_E, 4),
               event_day_new_share=round(SH_EVENT['新店'], 4)),
    fb=[dict(rule=r[0], obj=r[1], verdict=r[3], measure=r[4]) for r in FB],
    verdict='L2显著马太偏差（FB-01/02达L2+FB-06回路确认）',
    ab=AB,
)
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('KEY: top10 %+.1fpp | gini %+.4f | new %.2f%%(incl %.2f%%) | head mis %+.1fpp | top3 %+.1fpp hhi %+.1f%% | head imp %+.1f gmv %+.1f' % (
    D_TOP10, D_GINI, NEW_E * 100, NEW_SHARE_ALL * 100, HEAD_MIS_E, D_TOP3, D_CAT_HHI, D_HEAD_IMP, D_HEAD_GMV))
