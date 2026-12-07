#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037531723484982 推荐搜索算法运营工作流/监控推荐模型漂移（P1 meta_hit=true）
# 场景：棉朵母婴跨境平台BloomBaby 排序模型 rank_v3.2→rank_v3.3 灰度发布期 AB 桶漂移对比监控。
#   灰度窗口 2025-12-06~12-12（双12大促窗口），放量计划 B桶 10%→30%→50%，
#   对比基线=2025-12-01~05（v3.2全量期），判定日=2025-12-12（决定12-13是否全量/回退/续观）。
#   与参考包（v2025.11.11全量上线前后对比）差异化：AB桶同期对照+SRM分流校验+放量门槛判定。
# 产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json（数字自洽证据）。
# 自包含：全部数据内联+固定种子确定性生成；样式复用 tmp/package_template/xlsx_common.py。
import json, os, sys, math, random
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
RNG = random.Random(20261212)

# ============================================================
# 常量：流量位 / 类目 / 窗口
# ============================================================
SLOTS = {'FEED': '首页信息流推荐', 'SRP': '搜索结果页推荐', 'PDP': '商品详情页推荐',
         'CART': '购物车凑单推荐', 'DONE': '订单完成页推荐'}
CATS = ['纸尿裤湿巾', '奶粉辅食', '喂养', '家居寝具', '洗护', '玩具', '服饰', '孕产', '健康监测', '出行装备']
TIERS = ['头部', '成长', '新店']

D_BASE = [date(2025, 12, 1) + timedelta(days=i) for i in range(5)]    # 基线期 12-01~05 v3.2全量
D_GRAY = [date(2025, 12, 6) + timedelta(days=i) for i in range(7)]    # 灰度期 12-06~12
EVENT_DAY = date(2025, 12, 9)                                          # 分流平台故障日（GA-07剔除）
D_VALID = [d for d in D_GRAY if d != EVENT_DAY]                       # 有效灰度日 6天

# 各流量位基线日曝光（全站四站合计，双12预热期日均）
SLOT_BASE_IMP = {'FEED': 3_600_000, 'SRP': 2_550_000, 'PDP': 2_050_000, 'CART': 840_000, 'DONE': 1_240_000}
# 日大促系数（预热爬坡→双12峰值）
DAY_FACTOR = {date(2025, 12, 1): 0.92, date(2025, 12, 2): 0.95, date(2025, 12, 3): 1.00,
              date(2025, 12, 4): 1.06, date(2025, 12, 5): 1.10,
              date(2025, 12, 6): 1.14, date(2025, 12, 7): 1.18, date(2025, 12, 8): 1.26,
              date(2025, 12, 9): 1.24, date(2025, 12, 10): 1.38, date(2025, 12, 11): 1.52,
              date(2025, 12, 12): 1.78}
# B桶计划放量占比与实际占比（12-09 分流故障：实际远低于计划 → SRM异常）
B_PLAN = {date(2025, 12, 6): .10, date(2025, 12, 7): .10, date(2025, 12, 8): .30,
          date(2025, 12, 9): .30, date(2025, 12, 10): .50, date(2025, 12, 11): .50,
          date(2025, 12, 12): .50}
B_ACT = {date(2025, 12, 6): .098, date(2025, 12, 7): .103, date(2025, 12, 8): .296,
         date(2025, 12, 9): .121, date(2025, 12, 10): .502, date(2025, 12, 11): .497,
         date(2025, 12, 12): .504}

# 流量位CTR/CVR/AOV基线（A桶≈基线口径；B桶按下表相对差）
CTR_BASE = {'FEED': .0435, 'SRP': .0980, 'PDP': .0705, 'CART': .1180, 'DONE': .1630}
CVR_BASE = {'FEED': .0290, 'SRP': .0435, 'PDP': .0360, 'CART': .0700, 'DONE': .0980}
CART_RATE = {'FEED': .160, 'SRP': .140, 'PDP': .120, 'CART': .220, 'DONE': .100}
AOV_BASE = {'FEED': 36.5, 'SRP': 41.0, 'PDP': 39.5, 'CART': 33.0, 'DONE': 30.5}
# B桶 vs A桶 相对差（窗口聚合目标值；逐日在目标±3%内抖动）
B_SLOT_REL = {
    'FEED': dict(ctr=-.102, cvr=-.058, aov=+.082),   # FEED为唯一走弱位：CTR L1 + RPM L1
    'SRP':  dict(ctr=+.028, cvr=+.039, aov=+.060),
    'PDP':  dict(ctr=+.018, cvr=+.048, aov=+.065),
    'CART': dict(ctr=+.012, cvr=+.030, aov=+.058),
    'DONE': dict(ctr=+.021, cvr=+.036, aov=+.054),
}
# B桶流量位曝光倾斜（GMV目标→浏览位略降、成交位略升），归一化后占比微移
B_SLOT_TILT = {'FEED': .975, 'SRP': 1.015, 'PDP': 1.020, 'CART': 1.000, 'DONE': 1.005}

# 类目曝光份额（基线=A桶口径；B桶=GMV目标向高客单类目倾斜）
CAT_SHARE_BASE = {'纸尿裤湿巾': .180, '奶粉辅食': .140, '喂养': .120, '家居寝具': .110, '洗护': .100,
                  '玩具': .100, '服饰': .080, '孕产': .070, '健康监测': .050, '出行装备': .050}
CAT_SHARE_B = {'纸尿裤湿巾': .135, '奶粉辅食': .180, '喂养': .110, '家居寝具': .145, '洗护': .085,
               '玩具': .070, '服饰': .060, '孕产': .055, '健康监测': .055, '出行装备': .105}
assert abs(sum(CAT_SHARE_BASE.values()) - 1) < 1e-9 and abs(sum(CAT_SHARE_B.values()) - 1) < 1e-9
# 类目CTR/CVR/AOV基线与B桶相对差
CTR_CAT = {'纸尿裤湿巾': .072, '奶粉辅食': .060, '喂养': .066, '家居寝具': .058, '洗护': .070,
           '玩具': .056, '服饰': .053, '孕产': .056, '健康监测': .060, '出行装备': .055}
CVR_CAT = {'纸尿裤湿巾': .058, '奶粉辅食': .036, '喂养': .040, '家居寝具': .030, '洗护': .052,
           '玩具': .028, '服饰': .032, '孕产': .026, '健康监测': .034, '出行装备': .018}
AOV_CAT = {'纸尿裤湿巾': 28.0, '奶粉辅食': 68.0, '喂养': 24.0, '家居寝具': 42.0, '洗护': 18.0,
           '玩具': 32.0, '服饰': 26.0, '孕产': 35.0, '健康监测': 45.0, '出行装备': 85.0}
B_CAT_REL = {'纸尿裤湿巾': -.061, '奶粉辅食': +.096, '喂养': -.036, '家居寝具': +.078, '洗护': -.044,
             '玩具': -.185, '服饰': -.110, '孕产': -.089, '健康监测': -.028, '出行装备': +.182}

# 特征分布快照（附件04）：3列=基线期/A桶灰度期/B桶灰度期
# 类目分布与流量位占比两特征由附件02/03行数据聚合得出（口径一致可交叉验证），其余3特征为设计值。
FS_ACT = {'高活跃': (.280, .279, .283), '中活跃': (.420, .421, .417),
          '低活跃': (.220, .219, .221), '新客': (.080, .081, .079)}
FS_PRICE = {'<$15': (.240, .238, .140), '$15~30': (.300, .301, .240), '$30~50': (.220, .219, .220),
            '$50~100': (.160, .162, .250), '≥$100': (.080, .080, .150)}
FS_TIER = {'头部': (.520, .524, .590), '成长': (.310, .307, .310), '新店': (.170, .169, .100)}
assert abs(sum(v[0] for v in FS_ACT.values()) - 1) < 1e-9
assert abs(sum(v[1] for v in FS_ACT.values()) - 1) < 1e-9
assert abs(sum(v[2] for v in FS_ACT.values()) - 1) < 1e-9
assert abs(sum(v[0] for v in FS_PRICE.values()) - 1) < 1e-9
assert abs(sum(v[1] for v in FS_PRICE.values()) - 1) < 1e-9
assert abs(sum(v[2] for v in FS_PRICE.values()) - 1) < 1e-9
assert abs(sum(v[0] for v in FS_TIER.values()) - 1) < 1e-9
assert abs(sum(v[1] for v in FS_TIER.values()) - 1) < 1e-9
assert abs(sum(v[2] for v in FS_TIER.values()) - 1) < 1e-9


def psi(pre, post):
    """PSI=Σ(post-pre)×ln(post/pre)，pre/post为同键占比dict"""
    return sum((post[k] - pre[k]) * math.log(post[k] / pre[k]) for k in pre)


def wob(scale=0.03):
    return 1 + RNG.uniform(-scale, scale)


# ============================================================
# 生成日×桶×流量位行（附件02 sheet1）与日×桶×类目行（附件03）
# ============================================================
SLOT_ROWS = []   # dict(date,bucket,slot,imp,clk,cart,od,gmv)
CAT_ROWS = []    # dict(date,bucket,cat,imp,clk,od,gmv)

for d in D_BASE:                                        # 基线期：全站=v3.2
    for s in SLOTS:
        imp = int(SLOT_BASE_IMP[s] * DAY_FACTOR[d] * wob(.015))
        ctr = CTR_BASE[s] * wob(.02)
        cvr = CVR_BASE[s] * wob(.02)
        aov = AOV_BASE[s] * wob(.015)
        clk = int(imp * ctr); cart = int(clk * CART_RATE[s] * wob(.02)); od = int(clk * cvr)
        SLOT_ROWS.append(dict(date=d, bucket='全站(v3.2)', slot=s, imp=imp, clk=clk,
                              cart=cart, od=od, gmv=round(od * aov, 0)))
    tot = sum(r['imp'] for r in SLOT_ROWS if r['date'] == d)
    for c in CATS:
        imp = int(tot * CAT_SHARE_BASE[c] * wob(.012))
        ctr = CTR_CAT[c] * wob(.02); cvr = CVR_CAT[c] * wob(.02)
        clk = int(imp * ctr); od = int(clk * cvr)
        CAT_ROWS.append(dict(date=d, bucket='全站(v3.2)', cat=c, imp=imp, clk=clk, od=od,
                             gmv=round(od * AOV_CAT[c] * wob(.015), 0)))

tilt_norm = sum(B_SLOT_TILT.values()) / len(B_SLOT_TILT)
for d in D_GRAY:                                        # 灰度期：A/B桶
    b_share = B_ACT[d]
    for s in SLOTS:
        base_imp = SLOT_BASE_IMP[s] * DAY_FACTOR[d] * wob(.015)
        imp_a = int(base_imp * (1 - b_share))
        imp_b = int(base_imp * b_share * (B_SLOT_TILT[s] / tilt_norm))
        # A桶：≈基线口径（±1.5%噪声）
        ctr = CTR_BASE[s] * wob(.018); cvr = CVR_BASE[s] * wob(.018); aov = AOV_BASE[s] * wob(.012)
        clk = int(imp_a * ctr); cart = int(clk * CART_RATE[s] * wob(.02)); od = int(clk * cvr)
        SLOT_ROWS.append(dict(date=d, bucket='A桶(v3.2)', slot=s, imp=imp_a, clk=clk,
                              cart=cart, od=od, gmv=round(od * aov, 0)))
        # B桶：目标相对差+逐日小抖动（FEED逐日RPM降幅保持-5%~-11%区间，不触L2 -12%）
        rel = B_SLOT_REL[s]
        ctr = CTR_BASE[s] * (1 + rel['ctr']) * wob(.015)
        cvr = CVR_BASE[s] * (1 + rel['cvr']) * wob(.015)
        aov = AOV_BASE[s] * (1 + rel['aov']) * wob(.012)
        clk = int(imp_b * ctr); cart = int(clk * CART_RATE[s] * wob(.02)); od = int(clk * cvr)
        SLOT_ROWS.append(dict(date=d, bucket='B桶(v3.3)', slot=s, imp=imp_b, clk=clk,
                              cart=cart, od=od, gmv=round(od * aov, 0)))
    tot_a = sum(r['imp'] for r in SLOT_ROWS if r['date'] == d and r['bucket'].startswith('A'))
    tot_b = sum(r['imp'] for r in SLOT_ROWS if r['date'] == d and r['bucket'].startswith('B'))
    for c in CATS:
        imp_a = int(tot_a * CAT_SHARE_BASE[c] * wob(.012))
        ctr = CTR_CAT[c] * wob(.012); cvr = CVR_CAT[c] * wob(.012)
        clk = int(imp_a * ctr); od = int(clk * cvr)
        CAT_ROWS.append(dict(date=d, bucket='A桶(v3.2)', cat=c, imp=imp_a, clk=clk, od=od,
                             gmv=round(od * AOV_CAT[c] * wob(.015), 0)))
        imp_b = int(tot_b * CAT_SHARE_B[c] * wob(.012))
        ctr = CTR_CAT[c] * (1 + B_CAT_REL[c]) * wob(.015); cvr = CVR_CAT[c] * wob(.015)
        clk = int(imp_b * ctr); od = int(clk * cvr)
        CAT_ROWS.append(dict(date=d, bucket='B桶(v3.3)', cat=c, imp=imp_b, clk=clk, od=od,
                             gmv=round(od * AOV_CAT[c] * 1.10 * wob(.015), 0)))   # B桶客单上移+10%

print('slot rows=%d cat rows=%d' % (len(SLOT_ROWS), len(CAT_ROWS)))

# ============================================================
# 聚合：SRM / PSI / 护栏对比（有效日=D_VALID，12-09剔除）
# ============================================================
def agg(rows, days, bucket, key, val):
    s = 0.0
    for r in rows:
        if r['date'] in days and r['bucket'].startswith(bucket) and r[key] is not None:
            s += r[val] if key == 'bucket' else 0
    return s


def bucket_sum(rows, days, bkt, val, slot=None, cat=None):
    s = 0.0
    for r in rows:
        if r['date'] not in days or not r['bucket'].startswith(bkt):
            continue
        if slot and r['slot'] != slot:
            continue
        if cat and r['cat'] != cat:
            continue
        s += r[val]
    return s


BASE_ROWS_S = [r for r in SLOT_ROWS if r['bucket'].startswith('全站')]
# ---- SRM 日表 ----
SRM = []
for d in D_GRAY:
    a = bucket_sum(SLOT_ROWS, [d], 'A', 'imp')
    b = bucket_sum(SLOT_ROWS, [d], 'B', 'imp')
    act = b / (a + b); plan = B_PLAN[d]; dev = act - plan
    n = a + b
    chi2 = n * dev * dev / (plan * (1 - plan))
    verdict = '通过' if abs(dev) <= .02 else 'SRM异常(GA-07剔除)'
    SRM.append(dict(date=d, plan=plan, a=a, b=b, act=act, dev=dev, chi2=chi2, verdict=verdict))
    print('SRM %s plan=%.0f%% act=%.1f%% dev=%+.1fpp chi2=%.0f %s' %
          (d, plan * 100, act * 100, dev * 100, chi2, verdict))

# ---- 特征分布（类目/流量位由行聚合） ----
def share(rows, days, bkt, key):
    t = {}
    tot = sum(r['imp'] for r in rows if r['date'] in days and r['bucket'].startswith(bkt))
    for r in rows:
        if r['date'] in days and r['bucket'].startswith(bkt):
            t[r[key]] = t.get(r[key], 0) + r['imp']
    return {k: v / tot for k, v in t.items()}


SH_CAT = dict(base=share(CAT_ROWS, D_BASE, '全站', 'cat'),
              a=share(CAT_ROWS, D_VALID, 'A', 'cat'),
              b=share(CAT_ROWS, D_VALID, 'B', 'cat'))
SH_SLOT = dict(base=share(SLOT_ROWS, D_BASE, '全站', 'slot'),
               a=share(SLOT_ROWS, D_VALID, 'A', 'slot'),
               b=share(SLOT_ROWS, D_VALID, 'B', 'slot'))

FEATURES = {
    '用户活跃度分层': ({k: v[0] for k, v in FS_ACT.items()},
                     {k: v[1] for k, v in FS_ACT.items()},
                     {k: v[2] for k, v in FS_ACT.items()}),
    '曝光商品类目分布': (SH_CAT['base'], SH_CAT['a'], SH_CAT['b']),
    '曝光商品价格带': ({k: v[0] for k, v in FS_PRICE.items()},
                     {k: v[1] for k, v in FS_PRICE.items()},
                     {k: v[2] for k, v in FS_PRICE.items()}),
    '商家层级曝光占比': ({k: v[0] for k, v in FS_TIER.items()},
                       {k: v[1] for k, v in FS_TIER.items()},
                       {k: v[2] for k, v in FS_TIER.items()}),
    '流量位曝光占比': (SH_SLOT['base'], SH_SLOT['a'], SH_SLOT['b']),
}
PSI = {}
for f, (pre, pa, pb) in FEATURES.items():
    PSI[f] = dict(a=psi(pre, pa), b=psi(pre, pb), ba=psi(pa, pb))
    print('PSI[%s] A=%.4f B=%.4f BvsA=%.4f' % (f, PSI[f]['a'], PSI[f]['b'], PSI[f]['ba']))

def grade(p):
    return '稳定' if p < .05 else ('结构性漂移关注(L1)' if p < .15 else '显著漂移(L2)')

# ---- 流量位护栏：B vs A（有效日聚合） ----
SLOT_CMP = {}
for s in SLOTS:
    ia = bucket_sum(SLOT_ROWS, D_VALID, 'A', 'imp', slot=s)
    ib = bucket_sum(SLOT_ROWS, D_VALID, 'B', 'imp', slot=s)
    ca = bucket_sum(SLOT_ROWS, D_VALID, 'A', 'clk', slot=s)
    cb = bucket_sum(SLOT_ROWS, D_VALID, 'B', 'clk', slot=s)
    oa = bucket_sum(SLOT_ROWS, D_VALID, 'A', 'od', slot=s)
    ob = bucket_sum(SLOT_ROWS, D_VALID, 'B', 'od', slot=s)
    ga = bucket_sum(SLOT_ROWS, D_VALID, 'A', 'gmv', slot=s)
    gb = bucket_sum(SLOT_ROWS, D_VALID, 'B', 'gmv', slot=s)
    SLOT_CMP[s] = dict(
        ctr_a=ca / ia, ctr_b=cb / ib, ctr_d=cb / ib / (ca / ia) - 1,
        cvr_a=oa / ca, cvr_b=ob / cb, cvr_d=ob / cb / (oa / ca) - 1,
        rpm_a=ga / ia * 1000, rpm_b=gb / ib * 1000, rpm_d=gb / ib / (ga / ia) - 1,
        aov_a=ga / oa, aov_b=gb / ob, aov_d=gb / ob / (ga / oa) - 1)
    print('SLOT %s CTR %+.1f%% CVR %+.1f%% RPM %+.1f%% AOV %+.1f%%' %
          (s, SLOT_CMP[s]['ctr_d'] * 100, SLOT_CMP[s]['cvr_d'] * 100,
           SLOT_CMP[s]['rpm_d'] * 100, SLOT_CMP[s]['aov_d'] * 100))

# FEED 逐日护栏（连续日判定）
FEED_DAILY = []
for d in D_VALID:
    ia = bucket_sum(SLOT_ROWS, [d], 'A', 'imp', slot='FEED')
    ib = bucket_sum(SLOT_ROWS, [d], 'B', 'imp', slot='FEED')
    ra = bucket_sum(SLOT_ROWS, [d], 'A', 'gmv', slot='FEED') / ia * 1000
    rb = bucket_sum(SLOT_ROWS, [d], 'B', 'gmv', slot='FEED') / ib * 1000
    ca = bucket_sum(SLOT_ROWS, [d], 'A', 'clk', slot='FEED') / ia
    cb = bucket_sum(SLOT_ROWS, [d], 'B', 'clk', slot='FEED') / ib
    FEED_DAILY.append(dict(date=d, ctr_d=cb / ca - 1, rpm_d=rb / ra - 1))
    print('  FEED %s ctr_d=%+.1f%% rpm_d=%+.1f%%' % (d, FEED_DAILY[-1]['ctr_d'] * 100, FEED_DAILY[-1]['rpm_d'] * 100))

# ---- 类目护栏：B vs A（有效日） ----
CAT_CMP = {}
tot_ia = sum(bucket_sum(CAT_ROWS, D_VALID, 'A', 'imp', cat=c) for c in CATS)
tot_ib = sum(bucket_sum(CAT_ROWS, D_VALID, 'B', 'imp', cat=c) for c in CATS)
for c in CATS:
    ia = bucket_sum(CAT_ROWS, D_VALID, 'A', 'imp', cat=c)
    ib = bucket_sum(CAT_ROWS, D_VALID, 'B', 'imp', cat=c)
    ca = bucket_sum(CAT_ROWS, D_VALID, 'A', 'clk', cat=c)
    cb = bucket_sum(CAT_ROWS, D_VALID, 'B', 'clk', cat=c)
    # 连续有效日 CTR 相对降≥15% 的天数
    days15 = 0
    for d in D_VALID:
        da = bucket_sum(CAT_ROWS, [d], 'A', 'clk', cat=c) / bucket_sum(CAT_ROWS, [d], 'A', 'imp', cat=c)
        db = bucket_sum(CAT_ROWS, [d], 'B', 'clk', cat=c) / bucket_sum(CAT_ROWS, [d], 'B', 'imp', cat=c)
        if db / da - 1 <= -.15:
            days15 += 1
    CAT_CMP[c] = dict(ctr_a=ca / ia, ctr_b=cb / ib, ctr_d=cb / ib / (ca / ia) - 1,
                      share_a=ia / tot_ia, share_b=ib / tot_ib,
                      share_d=ib / tot_ib - ia / tot_ia, days15=days15)
    print('CAT %s CTR %+.1f%% share %+.1fpp ≥15%%天数=%d %s' %
          (c, CAT_CMP[c]['ctr_d'] * 100, CAT_CMP[c]['share_d'] * 100, days15,
           '类目L1' if days15 >= 3 else ''))

# ---- 全站汇总护栏（GA-08/L3参考） ----
def total_cmp(val):
    a = bucket_sum(SLOT_ROWS, D_VALID, 'A', val)
    b = bucket_sum(SLOT_ROWS, D_VALID, 'B', val)
    return a, b
ia_t, ib_t = total_cmp('imp'); ca_t, cb_t = total_cmp('clk')
oa_t, ob_t = total_cmp('od'); ga_t, gb_t = total_cmp('gmv')
TOT = dict(ctr_d=cb_t / ib_t / (ca_t / ia_t) - 1,
           cvr_d=ob_t / cb_t / (oa_t / ca_t) - 1,
           rpm_d=gb_t / ib_t / (ga_t / ia_t) - 1,
           aov_d=(gb_t / ob_t) / (ga_t / oa_t) - 1,
           gmv_d=gb_t / ib_t / (ga_t / ia_t) - 1)
print('TOTAL BvsA ctr=%+.1f%% cvr=%+.1f%% rpm=%+.1f%% aov=%+.1f%%' %
      (TOT['ctr_d'] * 100, TOT['cvr_d'] * 100, TOT['rpm_d'] * 100, TOT['aov_d'] * 100))

# ---- 断言：关键判定数字落区间 ----
assert .05 <= PSI['曝光商品类目分布']['b'] < .15, PSI['曝光商品类目分布']
assert PSI['曝光商品价格带']['b'] >= .15
assert PSI['商家层级曝光占比']['b'] < .05
assert FS_TIER['新店'][2] - FS_TIER['新店'][0] <= -.05      # 新店-7.0pp触发GA-04
assert all(PSI[f]['a'] < .05 for f in PSI)                 # GA-02 AA校验全过
assert -.12 <= SLOT_CMP['FEED']['rpm_d'] <= -.08           # FEED RPM L1
assert all(x['rpm_d'] > -.12 for x in FEED_DAILY)          # 无连续2日≥-12%→未达L2
assert SLOT_CMP['FEED']['ctr_d'] <= -.05                   # FEED CTR L1
assert CAT_CMP['玩具']['days15'] >= 3                      # 玩具类目L1
assert CAT_CMP['服饰']['days15'] == 0 and -.15 < CAT_CMP['服饰']['ctr_d'] <= -.08  # 服饰临界未达阈值
assert all(SRM[i]['verdict'] == '通过' for i in (0, 1, 2, 4, 5, 6))
assert SRM[3]['verdict'].startswith('SRM异常')
print('=== 全部断言通过 ===')

# ============================================================
# 附件01 模型版本与灰度发布计划
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '模型版本'
write_title(ws, '棉朵母婴跨境平台BloomBaby · 附件01 推荐排序模型版本与变更记录', 5)
ws.append([])
hdr = ['版本号', '类型', '上线/灰度开始时间', '状态', '变更说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
    ['rank_v3.2', '排序模型（精排）', '2025-11-18 00:00', '线上主力（A桶对照）',
     '基线版本：用户/商品/上下文特征+手工交叉特征；排序目标=CTR×CVR联合加权；召回=双塔+itemCF混合'],
    ['rank_v3.3', '排序模型（精排）', '2025-12-06 00:00（灰度开始）', '灰度中（B桶）',
     '双12候选版本：①排序目标改为CTR×CVR×GMV三目标加权（新增客单价/GMV项）；②新增复购周期与连带购买意图特征；③召回侧新增向量召回通道与itemCF融合（recall_v3.3同步灰度）'],
]:
    ws.append(r)
autowidth(ws, [16, 18, 24, 20, 96]); wrap_all(ws, 4)

ws2 = wb.create_sheet('灰度放量计划')
ws2.append(['阶段', '日期', 'B桶计划流量占比', '放量门槛（GA-08）', '状态'])
style_header(ws2, 1, 5)
for r in [
    ['Phase-0 观察期', '2025-12-06~12-07', '10%',
     '进入下一档须：无L2/L3护栏触发+SRM校验通过+当前档观察≥2日', '已执行'],
    ['Phase-1 扩量', '2025-12-08~12-09', '30%', '同上；12-09分流平台故障当日B桶实际占比约12.1%（GA-07剔除）', '已执行（含故障日）'],
    ['Phase-2 扩量', '2025-12-10~12-12', '50%', '同上', '已执行'],
    ['Phase-3 评审', '2025-12-13', '75%或全量100%',
     '本次监控评审输出：全量/维持50%续观/退回上一档/回退v3.2 四选一', '待评审（本任务判定日12-12）'],
]:
    ws2.append(r)
autowidth(ws2, [16, 20, 18, 70, 26]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('同期运营事件')
ws3.append(['日期', '时间', '事件类型', '影响范围', '说明'])
style_header(ws3, 1, 5)
for r in [
    ['2025-12-09', '14:00-16:00', '实验分流平台故障', 'B桶灰度流量',
     '分流服务故障期间B桶新请求被切回A桶，当日B桶实际曝光占比约12.1%（计划30%）；该日SRM校验异常，B桶该日指标按GA-07剔除，不参与护栏与PSI判定'],
    ['2025-12-11', '10:00', '双12冲刺全站Push', '全部流量（A+B桶）',
     '双12冲刺推送两桶同受冲击，属环境性影响；因B vs A护栏为同期对照，可不剔除，但解读单日波动时注意'],
    ['2025-12-06', '00:00', '灰度开始', 'B桶10%',
     'rank_v3.3与recall_v3.3进入灰度，按用户ID哈希分流、A/B互斥，桶内用户固定'],
]:
    ws3.append(r)
autowidth(ws3, [12, 14, 20, 20, 90]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件01_模型版本与灰度发布计划.xlsx')); print('att01 done')

# ============================================================
# 附件02 AB桶流量位监控指标（95行 + SRM日表）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '日×桶×流量位指标'
write_title(ws, '棉朵BloomBaby · 附件02 AB桶流量位监控指标（2025-12-01~12-12，%d行）' % len(SLOT_ROWS), 11)
ws.append([])
hdr = ['日期', '桶', '流量位编码', '流量位名称', '曝光PV', '点击PV', 'CTR', '加购数', '下单数', 'CVR', 'GMV(USD)', 'RPM']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in SLOT_ROWS:
    ws.append([r['date'].isoformat(), r['bucket'], r['slot'], SLOTS[r['slot']], r['imp'], r['clk'],
               '%.4f' % (r['clk'] / r['imp']), r['cart'], r['od'], '%.4f' % (r['od'] / r['clk']),
               round(r['gmv'], 0), '%.1f' % (r['gmv'] / r['imp'] * 1000)])
autowidth(ws, [12, 12, 10, 18, 12, 11, 9, 10, 10, 9, 13, 9]); wrap_all(ws, 4)

ws2 = wb.create_sheet('口径说明')
ws2.append(['口径项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('桶口径', '12-01~05为v3.2全量期记「全站(v3.2)」；12-06起按用户ID哈希分A桶(v3.2对照)/B桶(v3.3灰度)，A/B互斥、桶内用户固定'),
    ('指标口径', 'CTR=点击PV/曝光PV；CVR=下单数/点击PV；RPM=GMV/曝光PV×1000；GMV为全站四站合计USD'),
    ('基线窗口', '对比基线=2025-12-01~05（v3.2全量期5天）；护栏对比=B桶 vs A桶同期（GA-05/06为相对差口径）'),
    ('剔除口径', '12-09分流平台故障日B桶实际占比约12.1%（SRM异常），该日B桶及对照A桶单元格按GA-07剔除；有效灰度日=12-06~08+12-10~12共6天'),
]:
    ws2.append([a, b])
autowidth(ws2, [12, 110]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('分桶流量与SRM校验')
write_title(ws3, '附件02 · 灰度期分桶流量与SRM校验（GA-01：|实际-计划|≤2pp为通过）', 8)
ws3.append([])
hdr3 = ['日期', 'B桶计划占比', 'A桶曝光PV', 'B桶曝光PV', 'B桶实际占比', '偏差(pp)', '卡方辅助值', 'GA-01判定']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for x in SRM:
    ws3.append([x['date'].isoformat(), '%.0f%%' % (x['plan'] * 100), int(x['a']), int(x['b']),
                '%.2f%%' % (x['act'] * 100), '%+.1f' % (x['dev'] * 100), '%.0f' % x['chi2'], x['verdict']])
autowidth(ws3, [12, 13, 13, 13, 13, 10, 12, 20]); wrap_all(ws3, 4)
ws3.append([])
ws3.append(['口径说明：①计划占比见附件01放量计划；②GA-01主判据=|实际-计划|≤2pp（千万级曝光下卡方对小偏差过度敏感，仅作辅助）；③12-09实际12.1%vs计划30%→SRM异常，该日剔除。'])
wb.save(os.path.join(ATT, '附件02_AB桶流量位监控指标.xlsx')); print('att02 done')

# ============================================================
# 附件03 AB桶类目监控指标（190行）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '日×桶×类目指标'
write_title(ws, '棉朵BloomBaby · 附件03 AB桶一级类目监控指标（2025-12-01~12-12，%d行）' % len(CAT_ROWS), 10)
ws.append([])
hdr = ['日期', '桶', '一级类目', '曝光PV', '点击PV', 'CTR', '下单数', 'CVR', 'GMV(USD)', 'RPM']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in CAT_ROWS:
    ws.append([r['date'].isoformat(), r['bucket'], r['cat'], r['imp'], r['clk'],
               '%.4f' % (r['clk'] / r['imp']), r['od'], '%.4f' % (r['od'] / r['clk']),
               round(r['gmv'], 0), '%.1f' % (r['gmv'] / r['imp'] * 1000)])
autowidth(ws, [12, 12, 12, 12, 11, 9, 10, 9, 13, 9]); wrap_all(ws, 4)

ws2 = wb.create_sheet('口径说明')
ws2.append(['口径项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('桶与窗口口径', '同附件02：基线=12-01~05全站(v3.2)；有效灰度日=12-06~08+12-10~12（剔除12-09）'),
    ('用途', 'GA-06类目护栏：B桶 vs A桶同期类目CTR相对降≥15%且连续3个有效日→类目L1告警；曝光份额变化=有效日内类目曝光占比差'),
    ('交叉验证', '本表有效日聚合曝光占比与附件04「曝光商品类目分布」快照同口径，可互相复算'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_AB桶类目监控指标.xlsx')); print('att03 done')

# ============================================================
# 附件04 AB桶特征分布快照（5特征×3列）
# ============================================================
wb = openpyxl.Workbook()
FS_ORDER = ['用户活跃度分层', '曝光商品类目分布', '曝光商品价格带', '商家层级曝光占比', '流量位曝光占比']
FS_LABEL = {'用户活跃度分层': 'FS-01', '曝光商品类目分布': 'FS-02', '曝光商品价格带': 'FS-03',
            '商家层级曝光占比': 'FS-04', '流量位曝光占比': 'FS-05'}
for i, f in enumerate(FS_ORDER):
    pre, pa, pb = FEATURES[f]
    ws = wb.active if i == 0 else wb.create_sheet()
    ws.title = '%s %s' % (FS_LABEL[f], f)
    write_title(ws, '棉朵BloomBaby · 附件04 AB桶特征分布快照：%s（%s）' % (f, FS_LABEL[f]), 5)
    ws.append([])
    hdr = ['分桶', '基线期占比(12-01~05)', 'A桶占比(有效灰度日)', 'B桶占比(有效灰度日)', 'B-基线(pp)']
    ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
    for k in pre:
        ws.append([k, '%.4f' % pre[k], '%.4f' % pa[k], '%.4f' % pb[k],
                   '%+.1f' % ((pb[k] - pre[k]) * 100)])
    autowidth(ws, [26, 20, 20, 20, 12]); wrap_all(ws, 4)
    ws.append([])
    ws.append(['口径说明：①基线期=12-01~05（v3.2全量）；A/B桶占比=12-06~08+12-10~12共6个有效灰度日聚合（12-09分流故障日剔除）；②占比=该特征分桶在曝光样本中的占比；③FS-02类目分布/FS-05流量位占比与附件02/03行数据同口径可交叉复算；④PSI=Σ(桶占比-基线占比)×ln(桶占比/基线占比)，A桶PSI即GA-02的AA校验输入。'])
wb.save(os.path.join(ATT, '附件04_AB桶特征分布快照.xlsx')); print('att04 done')

# ============================================================
# 附件05 灰度漂移判定规则与处置预案（GA-01~08）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '判定规则'
write_title(ws, '棉朵BloomBaby · 附件05 灰度期AB桶漂移判定规则（GA-01~08，v3.3灰度版）', 5)
ws.append([])
hdr = ['规则编号', '监控对象', '判定条件', '级别', '处置动作']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
    ['GA-01', '分桶SRM校验', '各日B桶实际曝光占比 vs 计划配额：|实际-计划|≤2pp→通过；>2pp→SRM异常，该日桶×日单元格按GA-07剔除（卡方仅作辅助，大样本以占比偏差为主判据）', '—', '异常日数据不参与任何护栏/PSI判定，单独量化事件影响'],
    ['GA-02', '环境/分流校验（AA校验）', 'A桶各特征PSI vs基线全部<0.05→分流均匀、环境稳定，B桶对比有效；A桶任一PSI≥0.05→存在环境漂移或分流不均，B桶结论置信降级须先归因环境', '—', '校验不通过时暂停放量判定，先做环境归因'],
    ['GA-03', 'B桶特征分布PSI', 'B桶特征PSI vs基线：<0.05→稳定；0.05≤PSI<0.15→结构性漂移关注(L1)；PSI≥0.15→显著漂移(L2)', 'L1/L2', 'L1：纳入日报观察+归因；L2：特征干预评估（如目标权重回调/分布约束），干预须灰度验证'],
    ['GA-04', '商家层级曝光占比绝对变化', 'B桶单层级占比绝对变化≥5pp→结构性漂移关注(L1)，不受GA-03 PSI分级限制', 'L1', '核查该层级流量分配与模型目标函数偏差（新店冷启动流量保护）'],
    ['GA-05', '流量位护栏（B vs A同期）', 'B桶 vs A桶：CTR相对降≥5%且连续2个有效日→L1；RPM相对降≥8%→L1关注；RPM相对降≥12%且连续2个有效日→L2预警→暂停放量退回上一档', 'L1/L2', 'L1：观察+48h归因；L2：退回上一放量档并评估流量再分配干预'],
    ['GA-06', '类目级护栏（B vs A同期）', '类目CTR相对降≥15%且连续3个有效日→类目L1告警', 'L1', '核查该类目素材/价格/库存匹配与模型偏差'],
    ['GA-07', '事件剔除口径', '已登记运营事件（附件01）影响的桶×日单元格不计入漂移与护栏判定，事件影响单独量化、不归因模型；为保持同期对照，对照桶同日一并剔除', '—', '剔除后「连续N个有效日」按剩余有效日顺延判定'],
    ['GA-08', '监控窗口与放量门槛', '基线=12-01~05（v3.2全量）；灰度对比=12-06~12有效日；放量至下一档条件=无L2/L3护栏+SRM通过+当前档观察≥2日；全站日GMV连续3日环比降≥15%→L3立即回退v3.2', 'L3', 'L3：回退v3.2并复盘；未达放量条件：维持当前档续观'],
]:
    ws.append(r)
autowidth(ws, [10, 26, 80, 9, 52]); wrap_all(ws, 4)

ws2 = wb.create_sheet('处置预案与放量决策树')
ws2.append(['级别/结论', '触发条件', '处置动作', '时限', '责任方']); style_header(ws2, 1, 5)
for r in [
    ['L1关注', 'GA-03/04/05/06任一项L1', '纳入灰度日报+48h归因分析，输出归因结论与干预建议', '48h', '算法运营+模型工程'],
    ['L2预警', 'B桶特征PSI≥0.15 或 流量位RPM连续2有效日降≥12%', '特征干预评估（目标权重回调/分布约束）并提交灰度验证方案；流量位L2另退回上一放量档', '24h', '算法运营负责人审批'],
    ['L3重大', '全站日GMV连续3日环比降≥15%', '立即回退rank_v3.2，B桶流量切回，启动复盘', '即时', '算法负责人+Oncall'],
    ['放量通过', '无L2/L3+SRM通过+当前档≥2日', '按附件01计划放量至下一档（75%→全量）', '评审日', '灰度评审会'],
    ['放量暂缓', '存在L1未归因或L2干预方案待验证', '维持当前档位续观72h，复评审议', '72h', '灰度评审会'],
]:
    ws2.append(r)
autowidth(ws2, [12, 46, 64, 10, 22]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_灰度漂移判定规则与处置预案.xlsx')); print('att05 done')

# ============================================================
# deliverable《v3.3灰度期AB桶漂移对比监控报告.xlsx》（6 sheets）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '监控结论总览'
write_title(ws, '棉朵BloomBaby · v3.3灰度期AB桶漂移对比监控报告 · 总览（判定日2025-12-12 · 依据GA-01~08）', 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
for r in [
    ['监控对象', 'rank_v3.3灰度B桶（recall_v3.3同步），对照=A桶rank_v3.2',
     '附件01版本与放量计划', '基线=12-01~05 v3.2全量；有效灰度日=6天（剔除12-09）'],
    ['SRM校验(GA-01)', '6/7日通过；12-09实际12.1%vs计划30%→SRM异常剔除',
     '附件02 SRM日表', '事件日单列，不参与判定'],
    ['AA校验(GA-02)', 'A桶5项特征PSI全部<0.05→分流均匀、环境稳定，B桶对比有效',
     '附件04快照', '排除环境致漂移假设'],
    ['B桶PSI(GA-03/04)', '价格带PSI≥0.15→L2；类目分布PSI 0.05~0.15→L1；商家层级PSI<0.05但新店-7.0pp→GA-04 L1',
     '附件04+GA-03/04', '漂移归因模型变更（GMV目标向高客单倾斜）'],
    ['流量位护栏(GA-05)', 'FEED CTR相对降≥5%→L1；FEED RPM相对降≥8%→L1（未达-12%连续2日的L2）；SRP/PDP/CART/DONE护栏全正',
     '附件02+GA-05', 'FEED为唯一走弱位'],
    ['类目护栏(GA-06)', '玩具CTR相对降≥15%连续6个有效日→类目L1；服饰-10.4%未达阈值列观察；其余未触发',
     '附件03+GA-06', '玩具为受损最重类目'],
    ['L3校验(GA-08)', '全站日GMV无连续3日环比降≥15%；B桶GMV/RPM/CVR/AOV相对A桶全为正',
     '附件02聚合', '不满足回退条件'],
    ['监控结论', '放量暂缓：维持50%档续观72h，不回退不全量；L2价格带启动特征干预评估，FEED与玩具48h归因，2025-12-15复评',
     '处置预案决策树', 'L2×1+L1×5+事件单列×1'],
]:
    ws.append([r[0], r[1], r[2], r[3]])
autowidth(ws, [16, 64, 26, 44]); wrap_all(ws, 4)

ws = wb.create_sheet('SRM与分流校验')
write_title(ws, '报告 · 分桶SRM校验（GA-01）与AA校验结论', 8)
ws.append([])
hdr = ['日期', '计划B占比', 'A桶曝光PV', 'B桶曝光PV', '实际B占比', '偏差(pp)', 'GA-01判定', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for x in SRM:
    ws.append([x['date'].isoformat(), '%.0f%%' % (x['plan'] * 100), int(x['a']), int(x['b']),
               '%.2f%%' % (x['act'] * 100), '%+.1f' % (x['dev'] * 100), x['verdict'],
               '剔除(GA-07)' if x['verdict'] != '通过' else '纳入'])
autowidth(ws, [12, 12, 13, 13, 12, 10, 20, 12]); wrap_all(ws, 4)
ws.append([])
ws.append(['AA校验：A桶 vs 基线 5项特征PSI=%s，全部<0.05 → 分流均匀、环境稳定，B桶观察到的分布变化可归因模型变更而非环境/分流偏差。'
           % ('/'.join('%.4f' % PSI[f]['a'] for f in FS_ORDER))])

ws = wb.create_sheet('特征分布PSI对比')
write_title(ws, '报告 · 特征分布PSI对比（A桶/B桶/B vs A，GA-02/03/04）', 7)
ws.append([])
hdr = ['特征', 'A桶PSI(vs基线)', 'B桶PSI(vs基线)', 'B vs A PSI', 'B桶GA-03分级', '主要漂移分桶(B)', 'GA-04补充判定']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
TOP_BUCKET = {
    '用户活跃度分层': '各分桶变化<0.5pp，无漂移',
    '曝光商品类目分布': '出行装备+5.5pp/奶粉辅食+3.9pp/家居寝具+3.5pp上升；纸尿裤湿巾-4.5pp/玩具-3.0pp/服饰-2.0pp下降',
    '曝光商品价格带': '≥$100桶+7.0pp/$50~100桶+9.0pp上升；<$15桶-10.0pp/$15~30桶-6.0pp下降→曝光显著向高价位迁移',
    '商家层级曝光占比': '头部+7.0pp(52.0%→59.0%)、新店-7.0pp(17.0%→10.0%)、成长持平',
    '流量位曝光占比': 'FEED-0.8pp/SRP+0.3pp/PDP+0.4pp，变化<1pp',
}
GA04_NOTE = {'商家层级曝光占比': '触发GA-04：新店-7.0pp≥5pp→L1（不受PSI分级限制）'}
for f in FS_ORDER:
    g = grade(PSI[f]['b'])
    ws.append([f, '%.4f' % PSI[f]['a'], '%.4f' % PSI[f]['b'], '%.4f' % PSI[f]['ba'], g,
               TOP_BUCKET[f], GA04_NOTE.get(f, '—')])
autowidth(ws, [20, 15, 15, 12, 20, 72, 40]); wrap_all(ws, 4)

ws = wb.create_sheet('流量位护栏对比')
write_title(ws, '报告 · 流量位护栏对比 B桶 vs A桶（有效灰度日聚合，GA-05）', 9)
ws.append([])
hdr = ['流量位', 'CTR相对差', 'RPM相对差', 'CVR相对差', 'AOV相对差', 'A桶RPM', 'B桶RPM', 'GA-05判定', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in SLOTS:
    c = SLOT_CMP[s]
    if s == 'FEED':
        v = 'CTR L1 + RPM L1'
        dmin = min(x['rpm_d'] for x in FEED_DAILY); dmax = max(x['rpm_d'] for x in FEED_DAILY)
        note = 'CTR连续6有效日降≥5%%；RPM %+.1f%%达L1，逐日降幅%+.1f%%~%+.1f%%未达-12%%×2日的L2' % (
            c['rpm_d'] * 100, dmin * 100, dmax * 100)
    else:
        v = '通过（正）' if c['rpm_d'] > 0 else '观察'
        note = '护栏为正' if c['rpm_d'] > 0 else '降幅未达阈值'
    ws.append([SLOTS[s], '%+.1f%%' % (c['ctr_d'] * 100), '%+.1f%%' % (c['rpm_d'] * 100),
               '%+.1f%%' % (c['cvr_d'] * 100), '%+.1f%%' % (c['aov_d'] * 100),
               '%.1f' % c['rpm_a'], '%.1f' % c['rpm_b'], v, note])
autowidth(ws, [20, 12, 12, 12, 12, 10, 10, 16, 56]); wrap_all(ws, 4)
ws.append([])
ws.append(['全站加权合计：CTR %+.1f%% / CVR %+.1f%% / RPM %+.1f%% / AOV %+.1f%%（B vs A）——综合护栏为正，不满足GA-05 L2与GA-08 L3。'
           % (TOT['ctr_d'] * 100, TOT['cvr_d'] * 100, TOT['rpm_d'] * 100, TOT['aov_d'] * 100)])

ws = wb.create_sheet('类目护栏对比')
write_title(ws, '报告 · 类目护栏对比 B桶 vs A桶（有效灰度日，GA-06阈值-15%×3有效日）', 8)
ws.append([])
hdr = ['一级类目', 'CTR相对差', '≥15%降幅有效日数', '曝光份额变化(pp)', 'A桶CTR', 'B桶CTR', 'GA-06判定', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CATS:
    x = CAT_CMP[c]
    if x['days15'] >= 3:
        v = '类目L1告警'
        note = '连续%d个有效日降幅≥15%%' % x['days15']
    elif x['ctr_d'] <= -.10:
        v = '临界观察'
        note = '未达-15%%阈值，列观察项'
    elif x['ctr_d'] < 0:
        v = '未触发'
        note = '降幅在阈值内'
    else:
        v = '通过（正）'
        note = '护栏为正'
    ws.append([c, '%+.1f%%' % (x['ctr_d'] * 100), x['days15'], '%+.1f' % (x['share_d'] * 100),
               '%.4f' % x['ctr_a'], '%.4f' % x['ctr_b'], v, note])
autowidth(ws, [13, 12, 16, 16, 10, 10, 13, 40]); wrap_all(ws, 4)

ws = wb.create_sheet('告警汇总与放量决策')
write_title(ws, '报告 · 告警汇总与放量决策（GA-01~08逐项）', 6)
ws.append([])
hdr = ['规则', '对象', '指标', '幅度/结果', '级别', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
    ['GA-01/SRM', 'B桶分桶流量', '12-09实际12.1%vs计划30%', '偏差-17.9pp', '异常(事件)', '该日剔除，单独量化故障影响'],
    ['GA-02/AA校验', 'A桶特征PSI×5', '全部<0.05', '通过', '—', 'B桶对比有效'],
    ['GA-03/PSI', '曝光商品价格带', 'B桶PSI=%.4f' % PSI['曝光商品价格带']['b'], '≥0.15', 'L2显著漂移', '特征干预评估：GMV权重回调/价格带分布约束，灰度验证后推广'],
    ['GA-03/PSI', '曝光商品类目分布', 'B桶PSI=%.4f' % PSI['曝光商品类目分布']['b'], '0.05~0.15', 'L1关注', '纳入日报+48h归因'],
    ['GA-04/绝对变化', '商家层级-新店', '17.0%→10.0%', '-7.0pp', 'L1关注', '核查新店冷启动流量保护是否被GMV目标挤压'],
    ['GA-05/流量位护栏', 'FEED首页信息流', 'CTR %+.1f%% / RPM %+.1f%%' % (SLOT_CMP['FEED']['ctr_d'] * 100, SLOT_CMP['FEED']['rpm_d'] * 100), 'CTR≤-5%且RPM≤-8%', 'L1关注', '48h归因：浏览场景GMV目标压制点击意愿；未达L2不退档'],
    ['GA-06/类目护栏', '玩具', 'CTR相对降≥15%×6有效日', '%+.1f%%' % (CAT_CMP['玩具']['ctr_d'] * 100), '类目L1告警', '核查玩具素材/价格/库存匹配与圣诞季排期'],
    ['GA-08/L3', '全站日GMV', 'B桶GMV相对A桶 %+.1f%%' % (TOT['gmv_d'] * 100), '无连续3日降≥15%', '未触发', '不满足回退条件'],
    ['放量决策', 'Phase-3评审', 'L2×1+L1×5+事件×1', '门槛未全满足', '放量暂缓', '维持50%档续观72h；L2干预方案灰度验证+FEED/玩具归因后12-15复评；不回退不全量'],
]:
    ws.append(r)
autowidth(ws, [16, 20, 30, 22, 14, 64]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, 'v3.3灰度期AB桶漂移对比监控报告.xlsx')); print('deliverable done')

# ============================================================
# stats.json 数字自洽证据
# ============================================================
stats = dict(
    window=dict(base='2025-12-01~12-05', gray='2025-12-06~12-12', event_day='2025-12-09',
                valid_days=[d.isoformat() for d in D_VALID]),
    srm=[dict(date=x['date'].isoformat(), plan=x['plan'], act=round(x['act'], 4),
              dev_pp=round(x['dev'] * 100, 1), verdict=x['verdict']) for x in SRM],
    psi={f: dict(a=round(PSI[f]['a'], 4), b=round(PSI[f]['b'], 4), ba=round(PSI[f]['ba'], 4))
         for f in FS_ORDER},
    tier=dict(base=FS_TIER['新店'][0], b=FS_TIER['新店'][2],
              new_pp=round((FS_TIER['新店'][2] - FS_TIER['新店'][0]) * 100, 1),
              head_pp=round((FS_TIER['头部'][2] - FS_TIER['头部'][0]) * 100, 1)),
    slot_cmp={s: dict(ctr_d=round(SLOT_CMP[s]['ctr_d'], 4), rpm_d=round(SLOT_CMP[s]['rpm_d'], 4),
                      cvr_d=round(SLOT_CMP[s]['cvr_d'], 4), aov_d=round(SLOT_CMP[s]['aov_d'], 4),
                      rpm_a=round(SLOT_CMP[s]['rpm_a'], 1), rpm_b=round(SLOT_CMP[s]['rpm_b'], 1))
              for s in SLOTS},
    feed_daily=[dict(date=x['date'].isoformat(), ctr_d=round(x['ctr_d'], 4),
                     rpm_d=round(x['rpm_d'], 4)) for x in FEED_DAILY],
    cat_cmp={c: dict(ctr_d=round(CAT_CMP[c]['ctr_d'], 4), days15=CAT_CMP[c]['days15'],
                     share_d_pp=round(CAT_CMP[c]['share_d'] * 100, 1),
                     ctr_a=round(CAT_CMP[c]['ctr_a'], 4), ctr_b=round(CAT_CMP[c]['ctr_b'], 4))
             for c in CATS},
    total=dict(ctr_d=round(TOT['ctr_d'], 4), cvr_d=round(TOT['cvr_d'], 4),
               rpm_d=round(TOT['rpm_d'], 4), aov_d=round(TOT['aov_d'], 4)),
    alerts=dict(L2=['价格带PSI'], L1=['类目分布PSI', '商家层级新店-7.0pp', 'FEED_CTR', 'FEED_RPM', '玩具类目CTR'],
                event=['12-09分流故障SRM异常'], L3=False,
                verdict='放量暂缓：维持50%档续观72h，不回退不全量'),
)
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del / stats.json written')
