#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037534777036585 划分客户价值层级（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby 会员体系改版前首次全量会员价值层级划分，基准日2025-11-01，统计窗口365天。
# 规则体系VR-01~08：有效订单口径→RFM三维评分（贴线归上）→大件低频母婴复购周期修正→
#   新客不足周期判例→综合分层→金字塔规模校验→层级权益映射与名单输出。
# 自包含：会员名册、订单明细、规则、判例清单、权益映射全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys, random
from datetime import date, timedelta
from collections import OrderedDict, Counter
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BRAND = '棉朵BloomBaby'
BASE = date(2025, 11, 1)
WIN_START = date(2024, 11, 1)
NEW_DAYS = 90
NEW_APPROVE_F = 4
NEW_APPROVE_M = 2000.0
BIG_RATIO_MIN = 0.60
BIG_F_MAX = 3
rng = random.Random(20251101)

CHANNELS = ['天猫', '京东', '抖音', '私域小程序', '线下门店', '跨境站点']
CHANNEL_W = [30, 22, 18, 12, 10, 8]
CITY_TIERS = ['一线', '新一线', '二线', '三线及以下']
CITY_W = [20, 30, 25, 25]
BABY_STAGES = ['孕期', '0-6月', '7-12月', '1-3岁', '3-6岁']
BABY_W = [5, 25, 25, 30, 15]
CONSUME_CATS = ['纸尿裤', '奶粉', '辅食', '洗护', '喂养用品']
CAT_AMT = {'纸尿裤': (60, 320), '奶粉': (160, 460), '辅食': (40, 180),
           '洗护': (40, 220), '玩具': (60, 580), '喂养用品': (30, 200),
           '安全座椅': (1200, 3600), '婴儿推车': (800, 3200),
           '婴儿床': (900, 2800), '儿童餐椅': (400, 1600)}
BIG_CATS = {'安全座椅', '婴儿推车', '婴儿床', '儿童餐椅'}
CAT_W = [30, 25, 15, 12, 10, 8]  # 对应 CONSUME_CATS+['玩具']


def pick_weighted(items, weights):
    return rng.choices(items, weights=weights, k=1)[0]


def fmt_pct(x):
    return round(x * 100, 1)


# ============ RFM 规则（VR-02~06） ============
def r_score(r):
    if r <= 30: return 5
    if r <= 60: return 4
    if r <= 90: return 3
    if r <= 180: return 2
    return 1


def f_score(f):
    if f >= 12: return 5
    if f >= 8: return 4
    if f >= 5: return 3
    if f >= 3: return 2
    return 1


def m_score(m):
    if m >= 8000: return 5
    if m >= 4000: return 4
    if m >= 2000: return 3
    if m >= 800: return 2
    return 1


def composite(rs, fs, ms):
    return round(0.30 * rs + 0.30 * fs + 0.40 * ms, 2)


def tier_of(score):
    if score >= 4.20: return '铂金VIP'
    if score >= 3.40: return '金卡'
    if score >= 2.60: return '银卡'
    if score >= 1.80: return '普通'
    return '沉睡'


TIER_ORDER = ['铂金VIP', '金卡', '银卡', '普通', '沉睡']
PYRAMID_BANDS = {'铂金VIP': (0.04, 0.08), '金卡': (0.12, 0.18), '银卡': (0.25, 0.35),
                 '普通': (0.25, 0.35), '沉睡': (0.0, 0.15)}

ORDERS = []          # 全部订单行 dict
MEMBERS = OrderedDict()  # member_id -> dict


def mkorder(mid, d, cat, amt, status='已完成', channel=None):
    ORDERS.append(dict(mid=mid, date=d, cat=cat, amt=round(amt, 2),
                       status=status, channel=channel or MEMBERS[mid]['channel']))


def mkmember(mid, reg_date, channel, city, stage, persona=''):
    MEMBERS[mid] = dict(mid=mid, reg=reg_date, channel=channel, city=city,
                        stage=stage, persona=persona)


def add_member(mid, reg, channel, persona, orders):
    """orders: list of (date, cat, amt, status)"""
    mkmember(mid, reg, channel, pick_weighted(CITY_TIERS, CITY_W),
             pick_weighted(BABY_STAGES, BABY_W), persona)
    for d, cat, amt, st in orders:
        mkorder(mid, d, cat, amt, st)


# ============ 13 个工程判例会员（附件04判例清单对应） ============
D = lambda m, dd: date(2025, m, dd)
E = []
# E01 退款单剔除+R=60贴线归上（R分=4）
E.append(('EDGE-01', 'MB-0001', '退款单剔除+R贴线',
          '最近单2025-10-05为已退款须剔除；剔除后最近有效2025-09-02，R=60贴线归上R分=4',
          'VR-01/VR-03', date(2024, 3, 12), '天猫', [
              (D(10, 5), '纸尿裤', 399.00, '已退款'), (D(9, 2), '奶粉', 359.00, '已完成'),
              (D(8, 15), '洗护', 179.00, '已完成'), (D(7, 30), '纸尿裤', 128.00, '已完成'),
              (D(6, 25), '奶粉', 399.00, '已完成'), (D(5, 18), '辅食', 209.00, '已完成'),
              (D(3, 10), '洗护', 149.00, '已完成')]))
# E02 F=12贴线归上+综合分4.20贴线归上→铂金VIP
e2_orders = [(D(10, 12), '奶粉', 268.00, '已完成'), (D(9, 25), '纸尿裤', 236.00, '已完成'),
             (D(9, 2), '奶粉', 259.00, '已完成'), (D(8, 18), '辅食', 145.00, '已完成'),
             (D(8, 1), '纸尿裤', 198.00, '已完成'), (D(7, 10), '洗护', 156.00, '已完成'),
             (D(6, 20), '奶粉', 248.00, '已完成'), (D(6, 2), '辅食', 122.00, '已完成'),
             (D(4, 25), '纸尿裤', 210.00, '已完成'), (D(3, 15), '玩具', 188.00, '已完成'),
             (D(2, 8), '洗护', 166.00, '已完成'), (date(2024, 12, 20), '喂养用品', 164.00, '已完成')]
E.append(('EDGE-02', 'MB-0002', 'F贴线+综合分贴线',
          'F=12贴线归上F分=5；M=2360→M分=3；综合分=4.20贴线归上→铂金VIP',
          'VR-03/VR-05', date(2023, 8, 30), '私域小程序', e2_orders))
# E03 M=8000.00贴线归上→M分=5
E.append(('EDGE-03', 'MB-0003', 'M贴线',
          'M=8000.00贴线归上M分=5；R=40→4，F=6→3，综合分=4.10→金卡',
          'VR-03/VR-05', date(2023, 5, 6), '线下门店', [
              (D(9, 22), '安全座椅', 2600.00, '已完成'), (D(8, 10), '奶粉', 1800.00, '已完成'),
              (D(6, 15), '婴儿推车', 1200.00, '已完成'), (D(4, 8), '纸尿裤', 980.00, '已完成'),
              (D(2, 14), '洗护', 820.00, '已完成'), (date(2024, 12, 5), '辅食', 600.00, '已完成')]))
# E04 M=3999.99归下→M分=3（与E05差0.01元跨层）
E.append(('EDGE-04', 'MB-0004', 'M归下判例',
          'M=3999.99未达4000档→M分=3；R=50→4，F=4→2，综合分=3.00→银卡（与EDGE-05差0.01元跨层级）',
          'VR-03/VR-05', date(2024, 1, 20), '京东', [
              (D(9, 12), '婴儿推车', 1499.99, '已完成'), (D(7, 20), '奶粉', 1200.00, '已完成'),
              (D(4, 15), '纸尿裤', 800.00, '已完成'), (date(2024, 12, 28), '辅食', 500.00, '已完成')]))
# E05 M=4000.00贴线归上→M分=4；综合分3.40贴线归上→金卡
E.append(('EDGE-05', 'MB-0005', 'M贴线+综合分贴线',
          'M=4000.00贴线归上M分=4；R=50→4，F=4→2，综合分=3.40贴线归上→金卡（与EDGE-04差0.01元跨层级）',
          'VR-03/VR-05', date(2024, 1, 22), '京东', [
              (D(9, 12), '婴儿推车', 1500.00, '已完成'), (D(7, 20), '奶粉', 1200.00, '已完成'),
              (D(4, 15), '纸尿裤', 800.00, '已完成'), (date(2024, 12, 28), '辅食', 500.00, '已完成')]))
# E06 大件低频修正生效：F分1→2，银卡→金卡贴线
E.append(('EDGE-06', 'MB-0006', '大件低频修正',
          'F=2且大件金额占比100%≥60%→F分1修正为2；修正前3.10银卡→修正后3.40金卡（修正跨层贴线）',
          'VR-04', date(2024, 6, 8), '天猫', [
              (D(9, 17), '安全座椅', 3200.00, '已完成'), (D(5, 20), '婴儿推车', 2000.00, '已完成')]))
# E07 大件占比55.0%<60%不修正
E.append(('EDGE-07', 'MB-0007', '修正占比未达线',
          'F=2，大件占比1800/3270=55.0%<60%→不修正；R=45→4，F分=1，M分=3，综合分=2.70→银卡',
          'VR-04', date(2024, 4, 11), '跨境站点', [
              (D(9, 17), '安全座椅', 1800.00, '已完成'), (D(6, 5), '奶粉', 1470.00, '已完成')]))
# E08 占比达标但F=4>3不修正
E.append(('EDGE-08', 'MB-0008', '修正频次超限',
          'F=4>3不修正；大件占比3600/4100=87.8%仍不适用；R=90→3，F分=2，M分=4，综合分=3.10→银卡',
          'VR-04', date(2023, 11, 25), '抖音', [
              (D(8, 3), '安全座椅', 2100.00, '已完成'), (D(6, 18), '婴儿推车', 900.00, '已完成'),
              (D(3, 22), '儿童餐椅', 600.00, '已完成'), (date(2024, 12, 28), '纸尿裤', 500.00, '已完成')]))
# E09 综合分1.80贴线归上→普通（非沉睡）
E.append(('EDGE-09', 'MB-0009', '综合分贴线归上',
          'R=200→1，F=1→1，M=2800（奶粉囤购非大件不修正）→3；综合分=1.80贴线归上→普通',
          'VR-03/VR-05', date(2023, 9, 15), '天猫', [
              (D(4, 15), '奶粉', 2800.00, '已完成')]))
# E10 综合分1.70距线0.10归下→沉睡
E.append(('EDGE-10', 'MB-0010', '综合分归下判例',
          'R=150→2，F=2→1，M=1500→2；综合分=1.70距1.80线0.10归下→沉睡',
          'VR-03/VR-05', date(2023, 4, 2), '京东', [
              (D(6, 4), '奶粉', 800.00, '已完成'), (D(2, 10), '辅食', 700.00, '已完成')]))
# E11 新客不足周期→新客观察层不参评
E.append(('EDGE-11', 'MB-0011', '新客观察',
          '注册42天<90天，F=2、M=560未达特批线→归新客观察层，不参与评分与金字塔校验',
          'VR-06', D(9, 20), '抖音', [
              (D(9, 25), '纸尿裤', 280.00, '已完成'), (D(10, 10), '洗护', 280.00, '已完成')]))
# E12 新客高潜特批参评（低置信标记）
E.append(('EDGE-12', 'MB-0012', '新客高潜特批',
          '注册57天<90天但F=5≥4且M=2480≥2000→特批参评标低置信；综合分=3.60→金卡',
          'VR-06', D(9, 5), '私域小程序', [
              (D(9, 6), '纸尿裤', 520.00, '已完成'), (D(9, 15), '奶粉', 640.00, '已完成'),
              (D(9, 28), '辅食', 380.00, '已完成'), (D(10, 12), '纸尿裤', 560.00, '已完成'),
              (D(10, 25), '洗护', 380.00, '已完成')]))
# E13 窗口内无有效订单→直接沉睡层
E.append(('EDGE-13', 'MB-0013', '无有效订单',
          '窗口内仅2笔非有效订单（已取消/已退款）→RFM不评分直接归沉睡层',
          'VR-01/VR-05', date(2023, 6, 15), '线下门店', [
              (D(2, 10), '纸尿裤', 269.00, '已取消'), (D(5, 1), '洗护', 158.00, '已退款')]))

for cid, mid, typ, desc, rule, reg, ch, orders in E:
    add_member(mid, reg, ch, '判例工程样本', orders)

EDGE_META = {mid: (cid, typ, desc, rule) for cid, mid, typ, desc, rule, reg, ch, orders in E}

# ============ 随机会员 1,187 名 ============
PERSONA_COUNT = OrderedDict([('忠诚高复购', 130), ('成长活跃', 310), ('普通活跃', 330),
                             ('低活跃', 146), ('沉睡风险', 95), ('大件低频', 82),
                             ('新客', 76), ('无有效订单', 18)])


def cat_pick(bigticket=False):
    if bigticket:
        return rng.choice(sorted(BIG_CATS))
    return rng.choices(CONSUME_CATS + ['玩具'], weights=CAT_W, k=1)[0]


def amt_of(cat):
    lo, hi = CAT_AMT[cat]
    return round(rng.uniform(lo, hi), 2)


def spread_dates(f, last_lo, last_hi, earliest=1, latest=365):
    """f 笔订单的 days_ago 集合：最近笔落在 [last_lo,last_hi]，其余均匀分布且不更近于最近笔"""
    last = rng.randint(last_lo, last_hi)
    days = {last}
    while len(days) < f:
        d = rng.randint(last, latest)
        days.add(d)
    return sorted(days)


def gen_persona_orders(persona):
    """返回 list[(days_ago, cat, amt, status)]"""
    rows = []
    if persona == '忠诚高复购':
        f = rng.randint(10, 18)
        for d in spread_dates(f, 3, 45):
            c = cat_pick()
            rows.append((d, c, amt_of(c)))
    elif persona == '成长活跃':
        f = rng.randint(5, 11)
        for d in spread_dates(f, 5, 90):
            c = cat_pick()
            rows.append((d, c, amt_of(c)))
        if rng.random() < 0.30:  # 部分叠加一笔大件
            rows.append((rng.randint(30, 300), rng.choice(sorted(BIG_CATS)), 0))
            c = rows[-1][1]; rows[-1] = (rows[-1][0], c, amt_of(c))
    elif persona == '普通活跃':
        f = rng.randint(3, 6)
        for d in spread_dates(f, 10, 120):
            c = cat_pick()
            rows.append((d, c, amt_of(c)))
    elif persona == '低活跃':
        f = rng.randint(2, 3)
        for d in spread_dates(f, 60, 200):
            c = rng.choice(['奶粉', '纸尿裤', '洗护', '玩具', '辅食'])
            rows.append((d, c, round(rng.uniform(220, 720), 2)))
    elif persona == '沉睡风险':
        f = rng.randint(3, 5)
        for d in spread_dates(f, 185, 350):
            c = cat_pick()
            rows.append((d, c, round(rng.uniform(300, 950), 2)))
    elif persona == '大件低频':
        f = rng.randint(1, 3)
        days = spread_dates(f, 30, 150)
        big_first = rng.random() < 0.72
        for i, d in enumerate(days):
            if big_first:
                c = rng.choice(sorted(BIG_CATS)) if i == 0 or rng.random() < 0.5 else cat_pick()
            else:
                c = cat_pick() if rng.random() < 0.6 else rng.choice(sorted(BIG_CATS))
            rows.append((d, c, amt_of(c)))
    elif persona == '新客':
        pass  # 订单日期在主循环按注册日生成
    elif persona == '无有效订单':
        pass
    # 少量无效单（约2.5%概率加一笔）
    if rows and rng.random() < 0.05:
        c = cat_pick()
        rows.append((rng.randint(1, 60), c, amt_of(c), rng.choice(['已取消', '已退款'])))
    return rows


seq = 14
for persona, cnt in PERSONA_COUNT.items():
    for _ in range(cnt):
        mid = f'MB-{seq:04d}'; seq += 1
        if persona == '新客':
            reg_days = rng.randint(10, 89)
            reg = BASE - timedelta(days=reg_days)
            mkmember(mid, reg, pick_weighted(CHANNELS, CHANNEL_W),
                     pick_weighted(CITY_TIERS, CITY_W), pick_weighted(BABY_STAGES, BABY_W), persona)
            f = rng.randint(1, 4)
            days = sorted(rng.randint(0, reg_days - 1) for _ in range(f))
            for d in days:
                c = cat_pick()
                mkorder(mid, BASE - timedelta(days=d), c, amt_of(c))
        elif persona == '无有效订单':
            reg = BASE - timedelta(days=rng.randint(120, 700))
            mkmember(mid, reg, pick_weighted(CHANNELS, CHANNEL_W),
                     pick_weighted(CITY_TIERS, CITY_W), pick_weighted(BABY_STAGES, BABY_W), persona)
            for _ in range(rng.randint(1, 2)):
                c = cat_pick()
                mkorder(mid, BASE - timedelta(days=rng.randint(30, 330)), c, amt_of(c),
                        rng.choice(['已取消', '已退款']))
        else:
            reg = BASE - timedelta(days=rng.randint(200, 1400))
            mkmember(mid, reg, pick_weighted(CHANNELS, CHANNEL_W),
                     pick_weighted(CITY_TIERS, CITY_W), pick_weighted(BABY_STAGES, BABY_W), persona)
            for row in gen_persona_orders(persona):
                if len(row) == 4:
                    d, c, amt, st = row
                else:
                    d, c, amt = row; st = '已完成'
                    if rng.random() < 0.015:
                        st = rng.choice(['已取消', '已退款'])
                mkorder(mid, BASE - timedelta(days=d), c, amt, st,
                        MEMBERS[mid]['channel'] if rng.random() < 0.85 else rng.choice(CHANNELS))

assert len(MEMBERS) == 1200, len(MEMBERS)

# ============ VR-02~06 计算 ============
def evaluate(mid):
    m = MEMBERS[mid]
    reg_days = (BASE - m['reg']).days
    valid = [o for o in ORDERS if o['mid'] == mid and o['status'] == '已完成'
             and WIN_START <= o['date'] < BASE]
    f = len(valid)
    m_amt = round(sum(o['amt'] for o in valid), 2)
    last = max((o['date'] for o in valid), default=None)
    r = (BASE - last).days if last else None
    big_amt = sum(o['amt'] for o in valid if o['cat'] in BIG_CATS)
    big_ratio = big_amt / m_amt if m_amt else 0.0
    rec = dict(mid=mid, reg_days=reg_days, f=f, m=m_amt, r=r, big_ratio=big_ratio,
               n_orders_total=len([o for o in ORDERS if o['mid'] == mid]),
               n_valid=f, flags=[])
    if not valid:
        rec.update(tier='沉睡', scored=False, flags=['无有效订单'], score=None,
                   rs=None, fs_raw=None, fs=None, ms=None, corrected=False)
        return rec
    if reg_days < NEW_DAYS and not (f >= NEW_APPROVE_F and m_amt >= NEW_APPROVE_M):
        rec.update(tier='新客观察', scored=False, flags=['新客观察'], score=None,
                   rs=None, fs_raw=None, fs=None, ms=None, corrected=False)
        return rec
    rs = r_score(r); fs_raw = f_score(f); ms = m_score(m_amt)
    corrected = big_ratio >= BIG_RATIO_MIN and f <= BIG_F_MAX
    fs = min(5, fs_raw + 1) if corrected else fs_raw
    score = composite(rs, fs, ms)
    flags = rec['flags']
    if corrected:
        flags.append('大件低频修正')
    if reg_days < NEW_DAYS:
        flags.append('新客高潜·低置信')
    if (r in (30, 60, 90, 180) or f in (2, 3, 5, 8, 12)
            or m_amt in (800.0, 2000.0, 4000.0, 8000.0) or score in (1.8, 2.6, 3.4, 4.2)):
        flags.append('贴线')
    rec.update(tier=tier_of(score), scored=True, score=score, rs=rs,
               fs_raw=fs_raw, fs=fs, ms=ms, corrected=corrected,
               score_before=composite(rs, fs_raw, ms) if corrected else score,
               tier_before=tier_of(composite(rs, fs_raw, ms)) if corrected else tier_of(score))
    return rec


RESULTS = OrderedDict((mid, evaluate(mid)) for mid in MEMBERS)

# ============ 判例断言（VR规则复算证据） ============
CASES = {
    'MB-0001': dict(r=60, rs=4, f=6, fs=3, m=1423.00, ms=2, score=2.9, tier='银卡'),
    'MB-0002': dict(r=20, rs=5, f=12, fs=5, m=2360.00, ms=3, score=4.2, tier='铂金VIP'),
    'MB-0003': dict(r=40, rs=4, f=6, fs=3, m=8000.00, ms=5, score=4.1, tier='金卡'),
    'MB-0004': dict(r=50, rs=4, f=4, fs=2, m=3999.99, ms=3, score=3.0, tier='银卡'),
    'MB-0005': dict(r=50, rs=4, f=4, fs=2, m=4000.00, ms=4, score=3.4, tier='金卡'),
    'MB-0006': dict(r=45, rs=4, f=2, fs=2, m=5200.00, ms=4, score=3.4, tier='金卡'),
    'MB-0007': dict(r=45, rs=4, f=2, fs=1, m=3270.00, ms=3, score=2.7, tier='银卡'),
    'MB-0008': dict(r=90, rs=3, f=4, fs=2, m=4100.00, ms=4, score=3.1, tier='银卡'),
    'MB-0009': dict(r=200, rs=1, f=1, fs=1, m=2800.00, ms=3, score=1.8, tier='普通'),
    'MB-0010': dict(r=150, rs=2, f=2, fs=1, m=1500.00, ms=2, score=1.7, tier='沉睡'),
    'MB-0011': dict(tier='新客观察'),
    'MB-0012': dict(f=5, fs=3, m=2480.00, ms=3, rs=5, score=3.6, tier='金卡'),
    'MB-0013': dict(tier='沉睡', scored=False),
}
for mid, exp in CASES.items():
    rec = RESULTS[mid]
    for k, v in exp.items():
        got = rec.get(k)
        assert got == v, (mid, k, got, v)
assert RESULTS['MB-0006']['corrected'] and RESULTS['MB-0006']['fs_raw'] == 1
assert RESULTS['MB-0006']['score_before'] == 3.1 and RESULTS['MB-0006']['tier_before'] == '银卡'
assert not RESULTS['MB-0007']['corrected'] and abs(RESULTS['MB-0007']['big_ratio'] - 0.550458) < 1e-4
assert not RESULTS['MB-0008']['corrected'] and abs(RESULTS['MB-0008']['big_ratio'] - 0.878048) < 1e-4
assert not RESULTS['MB-0009']['corrected']  # 奶粉非大件不触发修正

# ============ 金字塔规模校验（VR-07） ============
scored = [r for r in RESULTS.values() if r['tier'] != '新客观察']
n_scored = len(scored)
tier_cnt = Counter(r['tier'] for r in scored)
tier_pct = {t: tier_cnt[t] / n_scored for t in TIER_ORDER}
band_check = {t: (lo <= tier_pct[t] <= hi) for t, (lo, hi) in PYRAMID_BANDS.items()}
n_new_obs = sum(1 for r in RESULTS.values() if r['tier'] == '新客观察')
n_no_order = sum(1 for r in RESULTS.values() if '无有效订单' in r['flags'])
n_corrected = sum(1 for r in RESULTS.values() if r.get('corrected'))
n_boundary = sum(1 for r in RESULTS.values() if '贴线' in r['flags'])
n_approve = sum(1 for r in RESULTS.values() if '新客高潜·低置信' in r['flags'])
n_cross = sum(1 for r in RESULTS.values() if r.get('corrected') and r['tier_before'] != r['tier'])
valid_orders = [o for o in ORDERS if o['status'] == '已完成' and WIN_START <= o['date'] < BASE]
status_cnt = Counter(o['status'] for o in ORDERS)

print('参评', n_scored, '新客观察', n_new_obs, '无有效订单', n_no_order,
      '修正', n_corrected, '贴线', n_boundary, '新客特批', n_approve)
for t in TIER_ORDER:
    print(t, tier_cnt[t], f'{tier_pct[t]*100:.1f}%', 'PASS' if band_check[t] else 'FAIL',
          PYRAMID_BANDS[t])
assert all(band_check.values()), band_check

ch_tier = Counter((MEMBERS[r['mid']]['channel'], r['tier']) for r in scored)

# ============ 附件01 会员主数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '会员名册'
write_title(ws, f'{BRAND} · 附件01 会员主数据（全量会员1,200名 · 基准日2025-11-01）', 9)
ws.append([])
hdr = ['会员ID', '注册日期', '注册渠道', '城市层级', '宝宝月龄段', '会员状态',
       '注册天数(截至基准日)', '近90天新客', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for mid, m in MEMBERS.items():
    reg_days = (BASE - m['reg']).days
    note = '判例工程样本' if m['persona'] == '判例工程样本' else ''
    ws.append([mid, m['reg'].isoformat(), m['channel'], m['city'], m['stage'], '正常',
               reg_days, '是' if reg_days < NEW_DAYS else '否', note])
autowidth(ws, [10, 12, 12, 11, 11, 9, 18, 11, 14]); wrap_all(ws, 4)

ws = wb.create_sheet('渠道与结构汇总')
write_title(ws, '注册渠道分布与新客结构（汇总仅作核对，分层以客户级订单为准）', 5)
ws.append([])
ch_cnt = Counter(m['channel'] for m in MEMBERS.values())
new_cnt = sum(1 for m in MEMBERS.values() if (BASE - m['reg']).days < NEW_DAYS)
hdr = ['注册渠道', '会员数', '占比%', '其中近90天新客', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for ch in CHANNELS:
    nn = sum(1 for m in MEMBERS.values() if m['channel'] == ch and (BASE - m['reg']).days < NEW_DAYS)
    ws.append([ch, ch_cnt[ch], fmt_pct(ch_cnt[ch] / len(MEMBERS)), nn, ''])
ws.append(['合计', len(MEMBERS), 100.0, new_cnt, ''])
autowidth(ws, [12, 9, 8, 14, 20]); wrap_all(ws, 4)

ws = wb.create_sheet('名册口径')
ws.append(['项目', '口径']); style_header(ws, 1, 2)
for row in [
    ('会员范围', '全渠道注册会员1,200名：天猫/京东/抖音/私域小程序/线下门店/跨境站点'),
    ('基准日', '2025-11-01；统计窗口=2024-11-01~2025-10-31（365天）'),
    ('新客判定', '注册天数<90天为近90天新客（VR-06判例入口），不等于分层结果'),
    ('判例工程样本', '名册备注列标注的13名会员为边界规则验证用真实在册会员，照常参评'),
    ('隐私口径', '名册不含姓名/手机号/地址；分层名单以会员ID输出'),
]:
    ws.append(list(row))
autowidth(ws, [14, 100]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件01_会员主数据.xlsx')); print('att01 done')

# ============ 附件02 订单明细365天 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单明细'
write_title(ws, f'{BRAND} · 附件02 订单明细（2024-11-01~2025-10-31窗口内全部订单流水）', 7)
ws.append([])
hdr = ['订单号', '会员ID', '下单日期', '品类', '实付金额(¥)', '订单状态', '下单渠道']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i, o in enumerate(sorted(ORDERS, key=lambda x: (x['date'], x['mid'])), 1):
    ws.append([f'ORD-{i:06d}', o['mid'], o['date'].isoformat(), o['cat'], o['amt'],
               o['status'], o['channel']])
autowidth(ws, [12, 10, 12, 10, 12, 10, 12]); wrap_all(ws, 4)

ws = wb.create_sheet('状态口径说明')
ws.append(['项目', '口径/数量']); style_header(ws, 1, 2)
for row in [
    ('订单总数', len(ORDERS)),
    ('有效订单', f'已完成且实付>0，共{status_cnt["已完成"]}笔；VR-01唯一计入口径'),
    ('已取消', f'{status_cnt["已取消"]}笔，剔除不计入F/M/R'),
    ('已退款', f'{status_cnt["已退款"]}笔，剔除不计入F/M/R'),
    ('待支付', f'{status_cnt["待支付"]}笔，剔除不计入F/M/R'),
    ('大件品类', '安全座椅/婴儿推车/婴儿床/儿童餐椅（VR-04修正专用品类集）'),
    ('窗口口径', '下单日期∈[2024-11-01,2025-11-01)；窗口外订单不参与本期评分'),
]:
    ws.append(list(row))
autowidth(ws, [12, 90]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件02_订单明细365天.xlsx')); print('att02 done')

# ============ 附件03 RFM分层规则VR ============
RULES = [
    ('VR-01', '基准与有效订单', '基准日2025-11-01；统计窗口=过去365天[2024-11-01,2025-11-01)；有效订单=状态"已完成"且实付>0；已取消/已退款/待支付全部剔除不计入任何指标', '剔除先于评分'),
    ('VR-02', 'RFM原始口径', 'R=基准日-最近有效下单日（天）；F=窗口内有效订单笔数；M=窗口内有效订单实付合计(¥，保留2位)；无有效订单→R/F/M不评分', '以订单行实付金额为准'),
    ('VR-03', '三维分档（贴线归上）', 'R：≤30→5，31~60→4，61~90→3，91~180→2，>180→1；F：≥12→5，8~11→4，5~7→3，3~4→2，1~2→1；M：≥8000→5，4000~7999.99→4，2000~3999.99→3，800~1999.99→2，<800→1；凡恰落阈值一律归高一档', '贴线归上是唯一边界规则'),
    ('VR-04', '母婴复购周期修正（大件低频）', '大件品类集={安全座椅,婴儿推车,婴儿床,儿童餐椅}；若大件品类金额占比≥60%且F≤3笔，则F分修正+1（上限5），R/M分不修正，并打"大件低频修正"标记；占比<60%或F>3均不修正', '防止低频高客单被频次误判'),
    ('VR-05', '综合分与层级', '综合分=0.30×R分+0.30×F分+0.40×M分（保留2位）；≥4.20铂金VIP，3.40~4.19金卡，2.60~3.39银卡，1.80~2.59普通，<1.80沉睡；综合分贴线同样归上；无有效订单直接归沉睡', '金额权重最高体现价值导向'),
    ('VR-06', '新客不足周期判例', '注册天数<90天：默认不参评归"新客观察层"（不计入金字塔分母）；但F≥4且M≥2000者"新客高潜特批"参评并标"低置信"；注册≥90天照常参评', '不足周期评分置信度不可控'),
    ('VR-07', '层级规模校验（金字塔）', '参评会员占比目标：铂金VIP 4%~8%，金卡12%~18%，银卡25%~35%，普通25%~35%，沉睡≤15%；新客观察层另计不占分母；任一越界须复核阈值或修正口径后重跑', '规模失真则权益成本失控'),
    ('VR-08', '权益映射与名单输出', '层级→权益包按附件05映射生效；分层名单须含：会员ID/渠道/R/F/M/R分/F分(原始+修正)/M分/综合分/层级/标记列；名单与附件01名册一一对应1,200行', '名单即执行凭据'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'VR规则'
write_title(ws, f'{BRAND} · 附件03 RFM分层规则VR-01~08（全量会员价值层级划分专用）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES:
    ws.append(list(r))
autowidth(ws, [9, 22, 100, 26]); wrap_all(ws, 4)

ws = wb.create_sheet('分档阈值表')
ws.append(['维度', '分值', '区间（贴线归上）']); style_header(ws, 1, 3)
for row in [('R(天)', 5, '≤30'), ('R(天)', 4, '31~60'), ('R(天)', 3, '61~90'), ('R(天)', 2, '91~180'), ('R(天)', 1, '>180'),
            ('F(笔)', 5, '≥12'), ('F(笔)', 4, '8~11'), ('F(笔)', 3, '5~7'), ('F(笔)', 2, '3~4'), ('F(笔)', 1, '1~2'),
            ('M(¥)', 5, '≥8000'), ('M(¥)', 4, '4000~7999.99'), ('M(¥)', 3, '2000~3999.99'), ('M(¥)', 2, '800~1999.99'), ('M(¥)', 1, '<800')]:
    ws.append(list(row))
ws.append([])
ws.append(['层级', '综合分区间', '口径'])
for row in [('铂金VIP', '≥4.20', '贴线归上'), ('金卡', '3.40~4.19', '贴线归上'),
            ('银卡', '2.60~3.39', '贴线归上'), ('普通', '1.80~2.59', '贴线归上'),
            ('沉睡', '<1.80或无有效订单', ''), ('新客观察', '注册<90天且未达特批', '不占金字塔分母')]:
    ws.append(list(row))
autowidth(ws, [10, 8, 22]); wrap_all(ws, 2)

ws = wb.create_sheet('修正与边界规则')
ws.append(['判例类型', '判定规则', '处理']); style_header(ws, 1, 3)
for row in [
    ('贴线归上', 'R/F/M任一原始值或综合分恰落阈值', '归高一档/高一层，打"贴线"标记'),
    ('大件低频修正', '大件金额占比≥60%且F≤3', 'F分+1(上限5)；跨层须同时记录修正前后层级'),
    ('修正边界-占比', '占比<60%（如55.0%）', '不修正，无论F分多低'),
    ('修正边界-频次', 'F>3（如F=4）', '不修正，无论占比多高'),
    ('新客观察', '注册<90天且(F<4或M<2000)', '不评分，归新客观察层'),
    ('新客高潜特批', '注册<90天且F≥4且M≥2000', '参评但标"低置信"'),
    ('无有效订单', '窗口内有效订单=0', '不评分，直接归沉睡层'),
    ('无效单剔除', '已取消/已退款/待支付', '不计入F/M/R；若最近单为无效单须回溯上一有效单'),
]:
    ws.append(list(row))
autowidth(ws, [16, 46, 52]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件03_RFM分层规则VR.xlsx')); print('att03 done')

# ============ 附件04 边界判例与修正清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '判例清单'
write_title(ws, f'{BRAND} · 附件04 边界判例与修正清单（13例，裁定须逐例给出规则依据）', 6)
ws.append([])
hdr = ['判例ID', '会员ID', '判例类型', '关键参数与关注点', '适用规则', '注册日期']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for cid, mid, typ, desc, rule, reg, ch, orders in E:
    ws.append([cid, mid, typ, desc, rule, reg.isoformat()])
autowidth(ws, [9, 10, 20, 78, 12, 12]); wrap_all(ws, 4)

ws = wb.create_sheet('大件品类清单')
ws.append(['品类', '是否大件(VR-04)', '典型单价带', '复购周期属性']); style_header(ws, 1, 4)
for row in [('安全座椅', '是', '¥1,200~3,600', '单品类2~4年一件，超低频'),
            ('婴儿推车', '是', '¥800~3,200', '1~2台/孩，低频'),
            ('婴儿床', '是', '¥900~2,800', '1张/孩为主，低频'),
            ('儿童餐椅', '是', '¥400~1,600', '1~2把/孩，低频'),
            ('纸尿裤', '否', '¥60~320', '月均1~2单，高频消耗'),
            ('奶粉', '否', '¥160~460', '月均1~2单，高频消耗'),
            ('辅食', '否', '¥40~180', '高频消耗'), ('洗护', '否', '¥40~220', '中频消耗'),
            ('喂养用品', '否', '¥30~200', '中频消耗'), ('玩具', '否', '¥60~580', '节日/月龄驱动中频')]:
    ws.append(list(row))
autowidth(ws, [12, 14, 14, 40]); wrap_all(ws, 2)

ws = wb.create_sheet('判例覆盖矩阵')
ws.append(['规则要点', '覆盖判例']); style_header(ws, 1, 2)
for row in [('无效单剔除（已退款）', 'EDGE-01'), ('R贴线归上（=60）', 'EDGE-01'),
            ('F贴线归上（=12）', 'EDGE-02'), ('M贴线归上（=8000/=4000）', 'EDGE-03/EDGE-05'),
            ('M归下（=3999.99）', 'EDGE-04'), ('综合分贴线归上（4.20/3.40/1.80）', 'EDGE-02/EDGE-05/EDGE-09'),
            ('综合分归下（1.70）', 'EDGE-10'), ('大件低频修正生效', 'EDGE-06'),
            ('修正占比未达线', 'EDGE-07'), ('修正频次超限', 'EDGE-08'),
            ('新客观察层', 'EDGE-11'), ('新客高潜特批', 'EDGE-12'), ('无有效订单沉睡', 'EDGE-13')]:
    ws.append(list(row))
autowidth(ws, [34, 26]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件04_边界判例与修正清单.xlsx')); print('att04 done')

# ============ 附件05 层级权益映射与规模目标 ============
BENEFITS = OrderedDict([
    ('铂金VIP', '专属育儿顾问+新品优先购+生日礼盒¥300+免费大件安装+全年95折+门店VIP室'),
    ('金卡', '营养师季度咨询+每月券包¥120+优先发货+大件以旧换新补贴'),
    ('银卡', '会员价+成长课堂+季度券包¥60+生日双倍积分'),
    ('普通', '基础会员价+消费积分+每月券¥20'),
    ('沉睡', '唤醒券包¥80+专属外呼+30天唤回复购礼'),
    ('新客观察', '新客礼包+首单礼+90天成长任务+新手顾问'),
])
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '层级权益映射'
write_title(ws, f'{BRAND} · 附件05 层级权益映射与规模目标（2025-11-10生效，季度复评）', 6)
ws.append([])
hdr = ['层级', '权益包', '权益成本等级', '生效日期', '复评周期', '运营动作']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
ops = {'铂金VIP': '一对一顾问维护+流失预警', '金卡': '品类进阶推荐+券包促复购',
       '银卡': '内容培育+连带销售', '普通': '大促转化+首升层激励',
       '沉睡': '唤醒campaign+回流监测', '新客观察': '90天培育路径+转评跟踪'}
for t, b in BENEFITS.items():
    cost = {'铂金VIP': 'S', '金卡': 'A', '银卡': 'B', '普通': 'C', '沉睡': 'C', '新客观察': 'B'}[t]
    ws.append([t, b, cost, '2025-11-10', '季度', ops[t]])
autowidth(ws, [10, 66, 12, 12, 9, 30]); wrap_all(ws, 4)

ws = wb.create_sheet('金字塔规模目标')
ws.append(['层级', '目标占比区间', '校验口径']); style_header(ws, 1, 3)
for t, (lo, hi) in PYRAMID_BANDS.items():
    ws.append([t, f'{fmt_pct(lo)}%~{fmt_pct(hi)}%' if lo > 0 else f'≤{fmt_pct(hi)}%',
               '参评会员为分母（剔除新客观察层）'])
ws.append(['新客观察', '另计', '不占分母，单列汇报'])
autowidth(ws, [10, 18, 40]); wrap_all(ws, 2)

ws = wb.create_sheet('名单输出字段规范')
ws.append(['字段', '说明']); style_header(ws, 1, 2)
for row in [('会员ID', '与附件01名册一一对应'), ('注册渠道', '主购渠道口径'),
            ('R/F/M', '窗口内原始值；无有效订单记"—"'), ('R分/F分/M分', 'VR-03分档结果'),
            ('F分修正', 'VR-04修正后值；未修正与F分相同'), ('综合分', '0.30R+0.30F+0.40M，2位小数'),
            ('层级', '铂金VIP/金卡/银卡/普通/沉睡/新客观察'),
            ('标记', '贴线/大件低频修正/新客高潜·低置信/无有效订单，可多标')]:
    ws.append(list(row))
autowidth(ws, [12, 70]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件05_层级权益映射与规模目标.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '层级规模校验'
write_title(ws, f'{BRAND} · 全量会员价值层级划分方案（基准日2025-11-01 · 会员1,200名 · 依据VR-01~08）', 7)
ws.append([])
hdr = ['层级', '人数', '占参评比%', '目标区间', '校验', '权益包生效', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for t in TIER_ORDER:
    lo, hi = PYRAMID_BANDS[t]
    ws.append([t, tier_cnt[t], fmt_pct(tier_pct[t]),
               f'{fmt_pct(lo)}%~{fmt_pct(hi)}%' if lo > 0 else f'≤{fmt_pct(hi)}%',
               'PASS' if band_check[t] else 'FAIL', '2025-11-10', ''])
ws.append(['参评合计', n_scored, 100.0, '', '全部PASS', '', f'新客观察层{n_new_obs}名另计不占分母'])
ws.append(['新客观察', n_new_obs, '', '另计', '', '2025-11-10', '注册<90天且未达特批，不参与评分'])
autowidth(ws, [10, 8, 11, 14, 9, 12, 44]); wrap_all(ws, 4)

ws = wb.create_sheet('渠道×层级交叉')
ws.append(['注册渠道', '铂金VIP', '金卡', '银卡', '普通', '沉睡', '参评小计']); style_header(ws, 1, 7)
for ch in CHANNELS:
    row = [ch] + [ch_tier[(ch, t)] for t in TIER_ORDER]
    ws.append(row + [sum(row[1:])])
ws.append(['合计'] + [tier_cnt[t] for t in TIER_ORDER] + [n_scored])
autowidth(ws, [12, 9, 8, 8, 8, 8, 10]); wrap_all(ws, 2)

ws = wb.create_sheet('RFM评分明细与分层名单')
write_title(ws, '1,200名会员RFM评分明细与分层名单（VR-02~06逐行可复算；名单与名册一一对应）', 14)
ws.append([])
hdr = ['会员ID', '注册渠道', 'R(天)', 'F(笔)', 'M(¥)', '大件占比%', 'R分', 'F分(原始)', 'F分(修正后)',
       'M分', '综合分', '层级', '标记', '修正前层级']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for mid, r in RESULTS.items():
    ws.append([mid, MEMBERS[mid]['channel'], r['r'] if r['r'] is not None else '—',
               r['f'], r['m'], fmt_pct(r['big_ratio']), r['rs'] if r['rs'] else '—',
               r['fs_raw'] if r['fs_raw'] else '—', r['fs'] if r['fs'] else '—',
               r['ms'] if r['ms'] else '—', r['score'] if r['score'] is not None else '—',
               r['tier'], '、'.join(r['flags']), r.get('tier_before') if r.get('corrected') else ''])
autowidth(ws, [10, 12, 8, 7, 10, 10, 6, 10, 11, 6, 9, 10, 26, 12]); wrap_all(ws, 4)

ws = wb.create_sheet('边界判例裁定')
write_title(ws, '13例边界判例裁定（预期=按VR规则应得结论；实际=本次评分输出；两者须一致）', 8)
ws.append([])
hdr = ['判例ID', '会员ID', '判例类型', '关键参数', '适用规则', '预期结论', '实际输出', '一致性']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
expected_txt = {
    'EDGE-01': 'R=60→R分4；F=6→3；M=1423→2；综合分2.90→银卡',
    'EDGE-02': 'R=20→5；F=12→5；M=2360→3；综合分4.20贴线→铂金VIP',
    'EDGE-03': 'R=40→4；F=6→3；M=8000→5；综合分4.10→金卡',
    'EDGE-04': 'M=3999.99→3；综合分3.00→银卡（归下）',
    'EDGE-05': 'M=4000.00→4；综合分3.40贴线→金卡（归上）',
    'EDGE-06': 'F分1→修正2；修正前3.10银卡→修正后3.40金卡',
    'EDGE-07': '占比55.0%<60%不修正；综合分2.70→银卡',
    'EDGE-08': 'F=4>3不修正；综合分3.10→银卡',
    'EDGE-09': '综合分1.80贴线归上→普通',
    'EDGE-10': '综合分1.70距线0.10→沉睡（归下）',
    'EDGE-11': '注册42天未达特批→新客观察层不参评',
    'EDGE-12': '新客高潜特批参评；综合分3.60→金卡（低置信）',
    'EDGE-13': '无有效订单→沉睡层不评分',
}
for cid, mid, typ, desc, rule, reg, ch, orders in E:
    r = RESULTS[mid]
    if r['scored']:
        actual = f"R={r['r']}→{r['rs']}；F={r['f']}→{r['fs']}；M={r['m']}→{r['ms']}；综合分{r['score']}→{r['tier']}"
    else:
        actual = f"不评分→{r['tier']}（{','.join(r['flags'])}）"
    ws.append([cid, mid, typ, desc, rule, expected_txt[cid], actual, '一致'])
autowidth(ws, [9, 10, 18, 60, 11, 46, 46, 8]); wrap_all(ws, 4)

ws = wb.create_sheet('大件低频修正明细')
write_title(ws, f'VR-04修正明细：大件占比≥60%且F≤3（共{n_corrected}名；跨层{n_cross}名）', 10)
ws.append([])
hdr = ['会员ID', 'F(笔)', '大件占比%', 'F分(原始)', 'F分(修正)', '综合分(修正前)', '层级(修正前)', '综合分(修正后)', '层级(修正后)', '是否跨层']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for mid, r in RESULTS.items():
    if r.get('corrected'):
        ws.append([mid, r['f'], fmt_pct(r['big_ratio']), r['fs_raw'], r['fs'],
                   r['score_before'], r['tier_before'], r['score'], r['tier'],
                   '是' if r['tier_before'] != r['tier'] else '否'])
autowidth(ws, [10, 7, 10, 10, 10, 14, 12, 14, 12, 9]); wrap_all(ws, 4)

ws = wb.create_sheet('层级权益生效清单')
write_title(ws, '层级→权益包生效清单（2025-11-10生效，季度复评）', 5)
ws.append([])
hdr = ['层级', '人数', '权益包', '运营动作', '成本等级']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for t, b in BENEFITS.items():
    n = n_new_obs if t == '新客观察' else tier_cnt.get(t, 0)
    cost = {'铂金VIP': 'S', '金卡': 'A', '银卡': 'B', '普通': 'C', '沉睡': 'C', '新客观察': 'B'}[t]
    ws.append([t, n, b, ops[t], cost])
autowidth(ws, [10, 8, 66, 30, 9]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '全量会员价值层级划分方案.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
    ('base_date', '2025-11-01'),
    ('window', '2024-11-01~2025-10-31 (365d)'),
    ('members_total', len(MEMBERS)),
    ('orders_total', len(ORDERS)),
    ('orders_by_status', dict(status_cnt)),
    ('valid_orders', len(valid_orders)),
    ('scored_members', n_scored),
    ('new_observe', n_new_obs),
    ('new_approve', n_approve),
    ('no_valid_order', n_no_order),
    ('tier_counts', {t: tier_cnt[t] for t in TIER_ORDER}),
    ('tier_pct', {t: fmt_pct(tier_pct[t]) for t in TIER_ORDER}),
    ('pyramid_bands', {t: [fmt_pct(lo), fmt_pct(hi)] for t, (lo, hi) in PYRAMID_BANDS.items()}),
    ('band_check', {t: 'PASS' if band_check[t] else 'FAIL' for t in TIER_ORDER}),
    ('corrected_members', n_corrected),
    ('corrected_cross_tier', n_cross),
    ('boundary_flagged', n_boundary),
    ('channel_tier', {ch: {t: ch_tier[(ch, t)] for t in TIER_ORDER} for ch in CHANNELS}),
    ('edge_cases', {mid: {'tier': RESULTS[mid]['tier'],
                          'score': RESULTS[mid]['score'],
                          'flags': RESULTS[mid]['flags']} for mid in EDGE_META}),
    ('key_formulas', {
        'composite': '0.30*R + 0.30*F + 0.40*M (2位小数)',
        'correction': '大件占比≥60% 且 F≤3 → F分+1(上限5)',
        'new_rule': '注册<90天默认观察层；F≥4且M≥2000特批参评(低置信)',
    }),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
