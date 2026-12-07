#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037448730677035 识别客户体验根因（P1 meta_hit=true）
# 场景：棉朵BloomBaby 2026Q1（2026-01~03）全渠道 NPS/CSAT 连续下滑复盘。
# 五大问题域（物流时效/尺码描述/客服响应/价格感知/履约破损）贡献度分解
# + 分渠道/分品类/分人群矩阵归因 + 头部根因排序与跨部门改进建议。
# 与同 s3 姊妹题 T5（7709037476781756196 差评文本专项根因下钻）区隔：
# 本题为全渠道宏观指标归因口径；与参考包 7705056375293923106（双11后11月口径）区隔：
# 本题期间为 2026Q1、指标为 NPS/CSAT 季度复盘。
# 产出：attachments 5份 + deliverables 1份(多Sheet含真实公式) + tmp/stats.json。
import calendar
import json
import os
import random
import sys
from collections import defaultdict

import openpyxl
from openpyxl.styles import PatternFill

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037448730677035'
RNG = random.Random(20260331)

# ============================================================
# 维度字典（与附件05口径一致）
# ============================================================
DOMAINS = ['物流时效', '尺码描述', '客服响应', '价格感知', '履约破损']
BASE_SCORE = {'物流时效': 4.30, '尺码描述': 4.20, '客服响应': 4.15,
              '价格感知': 4.10, '履约破损': 4.35}
DOM_W = {'物流时效': 0.25, '尺码描述': 0.20, '客服响应': 0.20,
         '价格感知': 0.15, '履约破损': 0.20}

CHANNELS = [
    ('Amazon US', 0.22), ('Amazon DE', 0.10), ('Amazon UK', 0.07),
    ('Shopify 独立站', 0.13), ('TikTok Shop US', 0.10), ('TikTok Shop UK', 0.06),
    ('Mercado Libre MX', 0.05), ('天猫官方旗舰店', 0.11), ('京东自营/POP', 0.08),
    ('微信小程序私域', 0.04), ('O2O 即时零售', 0.02),
    ('线下门店(SH-S01/CD-S01)', 0.02),
]
CH_NAME = [c[0] for c in CHANNELS]
CH_SHARE = {c[0]: c[1] for c in CHANNELS}
CH_CCY = {'Amazon US': 'USD', 'Amazon DE': 'EUR', 'Amazon UK': 'EUR',
          'Shopify 独立站': 'USD', 'TikTok Shop US': 'USD', 'TikTok Shop UK': 'EUR',
          'Mercado Libre MX': 'MXN'}
FX = {'USD': 7.10, 'EUR': 7.80, 'MXN': 0.41, 'CNY': 1.0}

CATEGORIES = [
    ('婴儿出行', 0.14), ('纸尿裤', 0.24), ('喂养辅食', 0.18),
    ('家居床品', 0.12), ('洗护耗材', 0.16), ('玩具早教', 0.16),
]
CAT_NAME = [c[0] for c in CATEGORIES]
CAT_SHARE = {c[0]: c[1] for c in CATEGORIES}
CAT_PRICE = {'婴儿出行': 1280.0, '纸尿裤': 169.0, '喂养辅食': 219.0,
             '家居床品': 459.0, '洗护耗材': 129.0, '玩具早教': 189.0}

SEGMENTS = ['新客', '老客', '高价值客户']
SEG_SHARE = {'新客': 0.30, '老客': 0.52, '高价值客户': 0.18}

MONTHS_Q4 = ['2025-10', '2025-11', '2025-12']
MONTHS_Q1 = ['2026-01', '2026-02', '2026-03']
ALL_MONTHS = MONTHS_Q4 + MONTHS_Q1
Q4_SET = set(MONTHS_Q4)
Q1_SET = set(MONTHS_Q1)

# 调研月度样本量（Q4基线 vs Q1复盘期）
SURVEY_N = {'2025-10': 168, '2025-11': 178, '2025-12': 152,
            '2026-01': 160, '2026-02': 142, '2026-03': 158}
TICKET_N = {'2025-10': 168, '2025-11': 182, '2025-12': 154,
            '2026-01': 168, '2026-02': 176, '2026-03': 186}
RETURN_N = {'2025-10': 102, '2025-11': 108, '2025-12': 96,
            '2026-01': 110, '2026-02': 118, '2026-03': 118}
REVIEW_N = {'2025-10': 88, '2025-11': 96, '2025-12': 82,
            '2026-01': 92, '2026-02': 104, '2026-03': 112}

MONTH_DRIFT = {'2025-10': 0.00, '2025-11': 0.02, '2025-12': 0.00,
               '2026-01': -0.10, '2026-02': -0.20, '2026-03': -0.30}
Q1_FACTOR = {'2026-01': 0.4, '2026-02': 0.7, '2026-03': 1.0}
DOMAIN_PEN = {'物流时效': -0.34, '尺码描述': -0.25, '客服响应': -0.19,
              '价格感知': -0.15, '履约破损': -0.12}
EXTRA_PEN_SCALE = 0.6  # 渠道/品类/人群附加惩罚的折减系数，避免多重叠加过深

# Q1 渠道×域 / 品类×域 / 人群×域 额外惩罚（仅Q1，按月因子放大）
CH_PEN = {
    '物流时效': {'Amazon DE': -0.55, 'Amazon UK': -0.50, 'Shopify 独立站': -0.40,
                 'Amazon US': -0.10, 'Mercado Libre MX': -0.15,
                 'TikTok Shop US': -0.05, 'TikTok Shop UK': -0.05},
    '尺码描述': {'TikTok Shop US': -0.45, 'TikTok Shop UK': -0.40,
                 '天猫官方旗舰店': -0.35, '京东自营/POP': -0.20,
                 'Amazon US': -0.10, '微信小程序私域': -0.10},
    '客服响应': {'微信小程序私域': -0.50, 'O2O 即时零售': -0.45,
                 'Mercado Libre MX': -0.35, '线下门店(SH-S01/CD-S01)': -0.20,
                 'Amazon US': -0.15, '京东自营/POP': -0.10},
    '价格感知': {'Amazon DE': -0.45, 'Amazon UK': -0.40, 'Mercado Libre MX': -0.35,
                 'Amazon US': -0.25, '京东自营/POP': -0.15},
    '履约破损': {'O2O 即时零售': -0.50, '京东自营/POP': -0.35,
                 '天猫官方旗舰店': -0.25, 'Amazon US': -0.20,
                 'Shopify 独立站': -0.20, 'Mercado Libre MX': -0.15},
}
CAT_PEN = {
    '物流时效': {'婴儿出行': -0.40, '家居床品': -0.20},
    '尺码描述': {'纸尿裤': -0.50, '玩具早教': -0.20, '喂养辅食': -0.10},
    '客服响应': {'家居床品': -0.10, '婴儿出行': -0.10},
    '价格感知': {'纸尿裤': -0.15, '洗护耗材': -0.10},
    '履约破损': {'家居床品': -0.30, '婴儿出行': -0.25, '玩具早教': -0.15},
}
SEG_PEN = {
    '尺码描述': {'新客': -0.35},
    '价格感知': {'新客': -0.20, '高价值客户': -0.15},
    '客服响应': {'高价值客户': -0.20},
    '物流时效': {'高价值客户': -0.10},
}
CH_CSAT_OFF = {'Amazon US': 0.03, 'TikTok Shop US': 0.02, 'TikTok Shop UK': 0.02,
               '线下门店(SH-S01/CD-S01)': 0.04, 'O2O 即时零售': -0.04,
               'Mercado Libre MX': -0.03, '微信小程序私域': -0.02}

# 工单/退货/评论的问题域概率（Q4基线 vs Q1复盘期，含"其他"）
DOM_PROB_Q4 = {'物流时效': 0.22, '尺码描述': 0.15, '客服响应': 0.19,
               '价格感知': 0.12, '履约破损': 0.10, '其他': 0.22}
DOM_PROB_Q1 = {'物流时效': 0.29, '尺码描述': 0.20, '客服响应': 0.17,
               '价格感知': 0.14, '履约破损': 0.11, '其他': 0.09}

CH_DOM_MULT = {
    '物流时效': {'Amazon DE': 1.9, 'Amazon UK': 1.8, 'Shopify 独立站': 1.6,
                 'Mercado Libre MX': 1.3, 'Amazon US': 1.1, 'TikTok Shop US': 0.8,
                 'TikTok Shop UK': 0.8, '天猫官方旗舰店': 0.8, '京东自营/POP': 0.8,
                 '微信小程序私域': 0.7, 'O2O 即时零售': 0.7,
                 '线下门店(SH-S01/CD-S01)': 0.6},
    '尺码描述': {'TikTok Shop US': 1.8, 'TikTok Shop UK': 1.7, '天猫官方旗舰店': 1.6,
                 '京东自营/POP': 1.3, 'Amazon US': 1.1, '微信小程序私域': 1.1,
                 '线下门店(SH-S01/CD-S01)': 1.2, 'Amazon DE': 1.0, 'Amazon UK': 1.0,
                 'Shopify 独立站': 1.0, 'Mercado Libre MX': 0.9, 'O2O 即时零售': 0.9},
    '客服响应': {'微信小程序私域': 1.7, 'O2O 即时零售': 1.6, 'Mercado Libre MX': 1.6,
                 '线下门店(SH-S01/CD-S01)': 1.3, '京东自营/POP': 1.2, 'Amazon US': 1.1,
                 'TikTok Shop US': 1.0, 'TikTok Shop UK': 1.0, '天猫官方旗舰店': 1.0,
                 'Amazon DE': 0.9, 'Amazon UK': 0.9, 'Shopify 独立站': 0.9},
    '价格感知': {'Amazon DE': 1.8, 'Amazon UK': 1.7, 'Mercado Libre MX': 1.5,
                 'Amazon US': 1.3, '京东自营/POP': 1.2, '天猫官方旗舰店': 1.1,
                 'Shopify 独立站': 1.1, '微信小程序私域': 0.9, 'O2O 即时零售': 0.8,
                 '线下门店(SH-S01/CD-S01)': 0.9, 'TikTok Shop US': 0.7,
                 'TikTok Shop UK': 0.7},
    '履约破损': {'O2O 即时零售': 2.0, '京东自营/POP': 1.6, '天猫官方旗舰店': 1.4,
                 'Amazon US': 1.2, 'Mercado Libre MX': 1.2, 'Shopify 独立站': 1.1,
                 'Amazon DE': 1.0, 'Amazon UK': 1.0, 'TikTok Shop US': 1.0,
                 'TikTok Shop UK': 1.0, '微信小程序私域': 0.8,
                 '线下门店(SH-S01/CD-S01)': 0.9},
    '其他': {ch: 1.0 for ch in CH_NAME},
}
CAT_DOM_MULT = {
    '物流时效': {'婴儿出行': 1.7, '家居床品': 1.3},
    '尺码描述': {'纸尿裤': 1.9, '玩具早教': 1.3, '喂养辅食': 1.1},
    '客服响应': {'家居床品': 1.3, '婴儿出行': 1.2},
    '价格感知': {'纸尿裤': 1.4, '洗护耗材': 1.2},
    '履约破损': {'家居床品': 1.6, '婴儿出行': 1.5, '玩具早教': 1.2},
    '其他': {c: 1.0 for c in CAT_NAME},
}
SEG_DOM_MULT = {
    '尺码描述': {'新客': 1.5, '高价值客户': 1.1},
    '客服响应': {'高价值客户': 1.3},
    '价格感知': {'新客': 1.3, '高价值客户': 1.2},
    '物流时效': {'高价值客户': 1.1},
}

# 首响基线（小时）与 Q1 恶化系数
FIRST_RESP_BASE = {'Amazon US': 2.8, 'Amazon DE': 3.2, 'Amazon UK': 3.4,
                   'Shopify 独立站': 5.5, 'TikTok Shop US': 4.0, 'TikTok Shop UK': 4.5,
                   'Mercado Libre MX': 9.5, '天猫官方旗舰店': 4.2, '京东自营/POP': 4.0,
                   '微信小程序私域': 7.0, 'O2O 即时零售': 1.6,
                   '线下门店(SH-S01/CD-S01)': 8.5}
HOTLINE_CH = {'微信小程序私域', 'O2O 即时零售', 'Mercado Libre MX',
              '线下门店(SH-S01/CD-S01)'}
Q1_FIRST_MULT = {'2026-01': 1.2, '2026-02': 1.55, '2026-03': 1.75}
Q1_FIRST_MULT_MILD = {'2026-01': 1.05, '2026-02': 1.15, '2026-03': 1.25}

SUBTAG = {
    '物流时效': ['配送延迟', '清关延误', '物流丢件', '签收超时', '派送范围受限'],
    '尺码描述': ['尺码偏小', '尺码偏大', '规格与页面不符', '月龄体重标注混乱', '试穿不合身'],
    '客服响应': ['首响超时', '回复质量差', '转人工困难', '退款进度咨询', '售后推诿'],
    '价格感知': ['价保申请', '涨价吐槽', '比价流失', '优惠券未生效', '满减规则争议'],
    '履约破损': ['包装破损', '商品损坏', '配件缺失', '二次封装疑虑', '临期发货'],
    '其他': ['发票问题', '优惠活动咨询', '账户问题', '产品咨询', '好评返现'],
}
RET_TYPE_DOMAIN = {
    '退货-尺码描述不符': '尺码描述', '退货-物流超时': '物流时效',
    '退货-清关延误取消': '物流时效', '丢件赔付': '物流时效',
    '退货-价保退差': '价格感知', '退货-比价流失': '价格感知',
    '退货-客服推诿': '客服响应', '退货-运费争议': '客服响应',
    '破损赔付-运输破损': '履约破损', '破损赔付-包装破损': '履约破损',
    '退货-主观不想要': '其他', '退货-拍错尺码': '其他', '换货-配件缺失': '其他',
}
RET_TYPES = list(RET_TYPE_DOMAIN.keys())
RET_BASE_PROB = {'退货-尺码描述不符': 0.16, '退货-物流超时': 0.14,
                 '退货-清关延误取消': 0.06, '丢件赔付': 0.05,
                 '退货-价保退差': 0.08, '退货-比价流失': 0.06,
                 '退货-客服推诿': 0.07, '退货-运费争议': 0.06,
                 '破损赔付-运输破损': 0.10, '破损赔付-包装破损': 0.06,
                 '退货-主观不想要': 0.10, '退货-拍错尺码': 0.04,
                 '换货-配件缺失': 0.02}
REVIEW_TXT = {
    '物流时效': ['物流太慢了，等了半个多月', '清关卡了好几天，物流信息不更新',
                 '说是加急发货结果还是老样子', '签收超时，快递员态度差'],
    '尺码描述': ['尺码和详情页标注完全对不上', '按页面尺码买的，穿起来大了一号',
                 'NB换版后尺码标注更乱了', '月龄体重标注混乱，不知道买几码'],
    '客服响应': ['客服回复太慢，等了一天', '问题转了三次人工也没人管',
                 '客服态度敷衍，退款一直没进度', '私域客服根本没人在线'],
    '价格感知': ['刚买就降价，申请价保被拒', '同款在TikTok直播间便宜不少',
                 '欧洲站价格比之前贵了两成', '优惠券说好可用结果结算没有'],
    '履约破损': ['收到时外箱严重变形', '奶瓶到手就是裂的',
                 '纸箱破损，怀疑里面也受损', '大件家具包装太简陋了'],
    '其他': ['发票抬头开错了', '客服态度还可以', '产品整体不错会回购',
             '物流包装可以更用心'],
}

# ============================================================
# 工具函数
# ============================================================
def wchoice(pairs, rng):
    keys = [p[0] for p in pairs]
    weights = [p[1] for p in pairs]
    return rng.choices(keys, weights=weights, k=1)[0]


def pick_dim(dim_type, key, month, rng):
    """按渠道/品类/人群乘子加权抽样问题域（含「其他」）。"""
    base = dict(DOM_PROB_Q1 if month in Q1_SET else DOM_PROB_Q4)
    if dim_type == 'ch':
        mult = {d: CH_DOM_MULT.get(d, {}).get(key, 1.0) for d in base}
    elif dim_type == 'cat':
        mult = {d: CAT_DOM_MULT.get(d, {}).get(key, 1.0) for d in base}
    else:
        mult = {d: SEG_DOM_MULT.get(d, {}).get(key, 1.0) for d in base}
    weighted = {d: base[d] * mult.get(d, 1.0) for d in base}
    total = sum(weighted.values())
    r = rng.random() * total
    acc = 0.0
    for d, w in weighted.items():
        acc += w
        if r <= acc:
            return d
    return list(weighted.keys())[-1]


def rand_day(month, rng):
    y, m = int(month[:4]), int(month[5:7])
    d = rng.randint(1, calendar.monthrange(y, m)[1])
    return f'{month}-{d:02d}'


def domain_mu(month, ch, cat, seg, d):
    mu = BASE_SCORE[d] + MONTH_DRIFT[month]
    if month in Q1_SET:
        f = Q1_FACTOR[month]
        mu += f * (DOMAIN_PEN[d]
                   + EXTRA_PEN_SCALE * (CH_PEN.get(d, {}).get(ch, 0.0)
                                        + CAT_PEN.get(d, {}).get(cat, 0.0)
                                        + SEG_PEN.get(d, {}).get(seg, 0.0)))
    return mu


def gen_domain_score(month, ch, cat, seg, d):
    mu = domain_mu(month, ch, cat, seg, d)
    return int(round(min(5.0, max(1.0, mu + RNG.gauss(0, 0.5)))))


def nps_bucket(sat):
    if sat >= 4.30:
        return (0.66, 0.24, 0.10)
    if sat >= 4.00:
        return (0.48, 0.34, 0.18)
    if sat >= 3.70:
        return (0.42, 0.38, 0.20)
    if sat >= 3.40:
        return (0.34, 0.42, 0.24)
    return (0.24, 0.42, 0.34)


def gen_recommend(sat, rng):
    p, q, r = nps_bucket(sat)
    u = rng.random()
    if u < p:
        return rng.choice([9, 10])
    if u < p + q:
        return rng.choice([7, 8])
    return rng.choices([0, 1, 2, 3, 4, 5, 6], weights=[1, 2, 3, 4, 5, 6, 7], k=1)[0]


def pick_complaint_domain(scores, rec, rng):
    """主诉问题域：低分域加权；promoter 多数为'无明显问题'。"""
    if rec >= 9 and rng.random() < 0.78:
        return '无明显问题'
    weights = [max(0.2, 5.2 - scores[d]) for d in DOMAINS]
    tot = sum(weights)
    r = rng.random() * tot
    acc = 0.0
    for d, w in zip(DOMAINS, weights):
        acc += w
        if r <= acc:
            return d
    return DOMAINS[-1]


def gen_channel(month, rng):
    return wchoice(CHANNELS, rng)


def gen_category(rng):
    return wchoice(CATEGORIES, rng)


def gen_segment(rng):
    return wchoice([(s, SEG_SHARE[s]) for s in SEGMENTS], rng)


# ============================================================
# 附件01 全渠道CX调研明细
# ============================================================
def generate_surveys():
    rows = []
    seq = defaultdict(int)
    for m in ALL_MONTHS:
        for _ in range(SURVEY_N[m]):
            ch = gen_channel(m, RNG)
            cat = gen_category(RNG)
            seg = gen_segment(RNG)
            scores = {d: gen_domain_score(m, ch, cat, seg, d) for d in DOMAINS}
            sat = sum(DOM_W[d] * scores[d] for d in DOMAINS)
            csat = round(min(5.0, max(1.0,
                          sat + CH_CSAT_OFF.get(ch, 0.0) + RNG.gauss(0, 0.10))), 1)
            rec = gen_recommend(sat, RNG)
            complaint = pick_complaint_domain(scores, rec, RNG)
            seq[m] += 1
            rows.append([f'SVY-{m.replace("-", "")}-{seq[m]:04d}', m, ch, cat, seg,
                         rec, csat] + [scores[d] for d in DOMAINS] + [complaint])
    return rows


# ============================================================
# 附件02 客服工单问题分类明细
# ============================================================
def gen_ticket_fields(m, ch, cat, seg, dom, rng):
    base = FIRST_RESP_BASE[ch]
    if m in Q1_SET:
        mult = Q1_FIRST_MULT[m] if ch in HOTLINE_CH else Q1_FIRST_MULT_MILD[m]
        # 客服响应域工单在热线渠道再放大
        if dom == '客服响应' and ch in HOTLINE_CH:
            mult *= 1.25
    else:
        mult = 1.0
    first_h = round(min(72.0, max(0.4, base * mult * rng.lognormvariate(0, 0.45))), 1)
    resolve_base = {'物流时效': 30.0, '尺码描述': 22.0, '客服响应': 26.0,
                    '价格感知': 20.0, '履约破损': 34.0, '其他': 18.0}[dom]
    resolve_h = round(min(168.0, max(2.0, resolve_base * mult * 0.8
                                    * rng.lognormvariate(0, 0.5))), 1)
    # 工单CSAT：Q4基线4.25，Q1随月份与热线渠道下滑
    csat_mu = 4.25 + MONTH_DRIFT[m] * 0.8
    if m in Q1_SET and ch in HOTLINE_CH:
        csat_mu -= 0.15 * Q1_FACTOR[m] * 2
    if dom == '客服响应':
        csat_mu -= 0.25 if m in Q1_SET else 0.10
    csat = int(round(min(5.0, max(1.0, csat_mu + rng.gauss(0, 0.55)))))
    solved = '是' if rng.random() < (0.92 if m in Q4_SET else 0.87) else '否'
    return first_h, resolve_h, csat, solved


def generate_tickets():
    rows = []
    seq = defaultdict(int)
    for m in ALL_MONTHS:
        for _ in range(TICKET_N[m]):
            ch = gen_channel(m, RNG)
            cat = gen_category(RNG)
            seg = gen_segment(RNG)
            dom = pick_dim('ch', ch, m, RNG)
            # 品类/人群对域分布的二次微调：以渠道为主、品类人群为辅
            if RNG.random() < 0.35:
                dom2 = pick_dim('cat', cat, m, RNG)
                if RNG.random() < 0.5:
                    dom = dom2
            if RNG.random() < 0.2:
                dom3 = pick_dim('seg', seg, m, RNG)
                if dom3 != '其他' and RNG.random() < 0.6:
                    dom = dom3
            sub = RNG.choice(SUBTAG[dom])
            first_h, resolve_h, csat, solved = gen_ticket_fields(m, ch, cat, seg, dom, RNG)
            seq[m] += 1
            note = ''
            if dom == '客服响应' and first_h > 12:
                note = '首响超时预警'
            elif dom == '履约破损' and solved == '否':
                note = '赔付流程处理中'
            rows.append([f'GD-{m.replace("-", "")}-{seq[m]:04d}', rand_day(m, RNG),
                         ch, cat, seg, dom, sub, first_h, resolve_h, csat, solved, note])
    return rows


# ============================================================
# 附件03 退货与履约异常明细
# ============================================================
def ret_type_for_domain(dom, rng):
    cands = [t for t, d in RET_TYPE_DOMAIN.items() if d == dom]
    if not cands:
        return '退货-主观不想要'
    return rng.choice(cands)


def generate_returns():
    rows = []
    seq = defaultdict(int)
    for m in ALL_MONTHS:
        for _ in range(RETURN_N[m]):
            ch = gen_channel(m, RNG)
            cat = gen_category(RNG)
            seg = gen_segment(RNG)
            # 退货类型：先按域概率抽样再映射类型
            dom = pick_dim('ch', ch, m, RNG)
            if RNG.random() < 0.4:
                dom = pick_dim('cat', cat, m, RNG)
            rtype = ret_type_for_domain(dom, RNG)
            if dom == '其他' and RNG.random() < 0.5:
                rtype = RNG.choice(['退货-主观不想要', '退货-拍错尺码', '换货-配件缺失'])
            # 金额：类目客单 × 数量 × 波动
            ccy = CH_CCY.get(ch, 'CNY')
            base_price = CAT_PRICE[cat]
            qty = RNG.choice([1, 1, 1, 2, 2, 3])
            amt_foreign = round(base_price * qty * RNG.uniform(0.85, 1.25), 2)
            amt_cny = round(amt_foreign * FX[ccy], 2)
            status = '已完成' if RNG.random() < 0.9 else '处理中'
            seq[m] += 1
            remark = ''
            if rtype.startswith('破损'):
                remark = '已触发破损赔付流程'
            elif rtype == '退货-清关延误取消':
                remark = '承运商确认清关扣留'
            rows.append([f'RT-{m.replace("-", "")}-{seq[m]:04d}', rand_day(m, RNG),
                         ch, cat, seg, rtype, RET_TYPE_DOMAIN[rtype],
                         f'{amt_foreign:.2f}', ccy, f'{amt_cny:.2f}', status, remark])
    return rows


# ============================================================
# 附件04 差评与VOC评论抽样
# ============================================================
def star_for(month, ch, rng, sat_idx):
    """sat_idx=该渠道月度均分指标(3.4~4.4)，映射到1-5星。"""
    mu = 1.3 + 0.68 * sat_idx
    return int(round(min(5.0, max(1.0, mu + rng.gauss(0, 0.75)))))


def channel_sat_index(month, ch):
    """渠道月度满意度指标：五域均值按权重（仅渠道维度惩罚，不含噪声，用于评论星级校准）。"""
    vals = []
    for d in DOMAINS:
        mu = BASE_SCORE[d] + MONTH_DRIFT[month]
        if month in Q1_SET:
            mu += Q1_FACTOR[month] * (DOMAIN_PEN[d] + CH_PEN.get(d, {}).get(ch, 0.0))
        vals.append(mu)
    return sum(DOM_W[d] * v for d, v in zip(DOMAINS, vals))


def generate_reviews():
    rows = []
    seq = defaultdict(int)
    for m in ALL_MONTHS:
        for _ in range(REVIEW_N[m]):
            ch = gen_channel(m, RNG)
            cat = gen_category(RNG)
            seg = gen_segment(RNG)
            sat_idx = channel_sat_index(m, ch)
            star = star_for(m, ch, RNG, sat_idx)
            if star <= 3:
                dom = pick_dim('ch', ch, m, RNG)
                if RNG.random() < 0.35:
                    dom = pick_dim('cat', cat, m, RNG)
            else:
                dom = '无' if RNG.random() < 0.82 else pick_dim('ch', ch, m, RNG)
            txt_pool = REVIEW_TXT.get(dom if dom != '无' else '其他', REVIEW_TXT['其他'])
            txt = RNG.choice(txt_pool)
            helpful = int(round(min(240, max(0, RNG.lognormvariate(2.6, 0.9)))))
            seq[m] += 1
            rows.append([f'RV-{m.replace("-", "")}-{seq[m]:04d}', rand_day(m, RNG),
                         ch, cat, seg, star, dom, txt, helpful])
    return rows


# ============================================================
# 聚合计算（stats核心）
# ============================================================
def mean(xs):
    return sum(xs) / len(xs) if xs else 0.0


def compute_survey_agg(surveys):
    """返回 dict: monthly指标 / 域均分按 (period, dim, key, domain)"""
    out = {'monthly': {}, 'domain_means': {}}
    # 月度 NPS/CSAT
    for m in ALL_MONTHS:
        rs = [r for r in surveys if r[1] == m]
        n = len(rs)
        promoters = sum(1 for r in rs if r[5] >= 9)
        detractors = sum(1 for r in rs if r[5] <= 6)
        nps = round((promoters - detractors) / n * 100, 1)
        csat = round(mean([r[6] for r in rs]), 2)
        out['monthly'][m] = {'n': n, 'nps': nps, 'csat': csat,
                             'promoters': promoters, 'detractors': detractors}
    # 域均分：period(Q4/Q1) × dim × key × domain
    dims = [('ch', 2, CH_NAME), ('cat', 3, CAT_NAME), ('seg', 4, SEGMENTS),
            ('all', None, ['ALL'])]
    for period, months in [('Q4', MONTHS_Q4), ('Q1', MONTHS_Q1)]:
        for dim_i, key_i, keys in dims:
            for key in keys:
                for d_i, d in enumerate(DOMAINS):
                    col = 7 + d_i
                    vals = [r[col] for r in surveys
                            if r[1] in months
                            and (key_i is None or r[key_i] == key)]
                    out['domain_means'][(period, dim_i, key, d)] = round(mean(vals), 3)
    # 渠道月度 NPS/CSAT（供趋势表）
    ch_m = {}
    for m in ALL_MONTHS:
        for ch in CH_NAME:
            rs = [r for r in surveys if r[1] == m and r[2] == ch]
            if not rs:
                continue
            promoters = sum(1 for r in rs if r[5] >= 9)
            detractors = sum(1 for r in rs if r[5] <= 6)
            ch_m[(m, ch)] = {
                'n': len(rs),
                'nps': round((promoters - detractors) / len(rs) * 100, 1),
                'csat': round(mean([r[6] for r in rs]), 2)}
    out['channel_monthly'] = ch_m
    # 季度池化指标（AR-01：季度值=当季月度样本池化，非月度均值再平均）
    out['quarterly'] = {}
    for period, months in [('Q4', MONTHS_Q4), ('Q1', MONTHS_Q1)]:
        rs = [r for r in surveys if r[1] in months]
        n = len(rs)
        promoters = sum(1 for r in rs if r[5] >= 9)
        detractors = sum(1 for r in rs if r[5] <= 6)
        out['quarterly'][period] = {
            'n': n,
            'nps': round((promoters - detractors) / n * 100, 1),
            'csat': round(mean([r[6] for r in rs]), 2)}
    return out


def compute_voice(tickets, returns, reviews):
    """Q1/Q4 负面声量：工单(全部五域) + 差评(≤3星且域∈五域) + 退货异常(关联域∈五域)。"""
    voice = defaultdict(int)   # (period, dim, key, domain) -> count
    detail = defaultdict(int)  # (source, period, dim, key, domain)
    for t in tickets:
        m, ch, cat, seg, dom = t[1][:7], t[2], t[3], t[4], t[5]
        if dom not in DOMAINS:
            continue
        period = 'Q4' if m in Q4_SET else 'Q1'
        for dim, key in [('ch', ch), ('cat', cat), ('seg', seg), ('all', 'ALL')]:
            voice[(period, dim, key, dom)] += 1
        detail[('ticket', period, 'all', 'ALL', dom)] += 1
    for r in returns:
        m, ch, cat, seg = r[1][:7], r[2], r[3], r[4]
        dom = RET_TYPE_DOMAIN.get(r[5], '其他')
        if dom not in DOMAINS:
            continue
        period = 'Q4' if m in Q4_SET else 'Q1'
        for dim, key in [('ch', ch), ('cat', cat), ('seg', seg), ('all', 'ALL')]:
            voice[(period, dim, key, dom)] += 1
        detail[('return', period, 'all', 'ALL', dom)] += 1
    for v in reviews:
        m, ch, cat, seg = v[1][:7], v[2], v[3], v[4]
        if v[5] > 3:
            continue
        dom = v[6]
        if dom not in DOMAINS:
            continue
        period = 'Q4' if m in Q4_SET else 'Q1'
        for dim, key in [('ch', ch), ('cat', cat), ('seg', seg), ('all', 'ALL')]:
            voice[(period, dim, key, dom)] += 1
        detail[('review', period, 'all', 'ALL', dom)] += 1
    return voice, detail


def contribution(decline, voice_q1):
    """贡献度分解：share_d × m_d 归一化。decline/voice 均为 dict domain->value。"""
    total_voice = sum(voice_q1.get(d, 0) for d in DOMAINS)
    rows = {}
    raw_total = 0.0
    for d in DOMAINS:
        share = voice_q1.get(d, 0) / total_voice if total_voice else 0.0
        m = decline.get(d, 0.0)
        raw = share * m
        raw_total += raw
        rows[d] = {'voice': voice_q1.get(d, 0), 'share': share,
                   'decline': m, 'raw': raw}
    for d in DOMAINS:
        rows[d]['contrib'] = rows[d]['raw'] / raw_total if raw_total else 0.0
    ranking = sorted(DOMAINS, key=lambda d: -rows[d]['contrib'])
    return rows, ranking, raw_total, total_voice


# ============================================================
# 附件生成
# ============================================================
def write_table(wb, sheet_name, title, headers, rows, widths):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


def generate_attachments(surveys, tickets, returns, reviews, agg, voice, detail):
    # ---------- 附件01 调研明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    hdr = ['调研编号', '调研月份', '渠道', '购买品类', '客户人群', '推荐意愿(0-10)',
           '整体满意度(1-5)', '物流时效评分', '尺码描述评分', '客服响应评分',
           '价格感知评分', '履约完好度评分', '主诉问题域']
    rows = [[r[i] for i in range(len(hdr))] for r in surveys]
    write_table(wb, '调研明细',
                '2025-10~2026-03全渠道CX调研明细（NPS/CSAT+五域满意度评分）',
                hdr, rows, [20, 11, 20, 10, 11, 13, 13, 12, 12, 12, 12, 13, 12])
    write_table(wb, '口径说明', '调研数据口径',
                ['项目', '口径'], [
                    ['调研窗口', '2025-10-01~2026-03-31，共6个自然月；2025Q4为环比基线，2026Q1为复盘期'],
                    ['样本量', '月度分层抽样：按渠道GMV权重分配，单月142~178份，有效回收率≥85%'],
                    ['NPS口径', 'NPS=%推荐者(9-10分)-%贬损者(0-6分)，分母=当月有效样本'],
                    ['CSAT口径', '整体满意度为1-5分单题评分，报告取算术平均'],
                    ['五域评分', '物流时效/尺码描述/客服响应/价格感知/履约完好度各1-5分单题评分，均为该受访者本次购买体验评价'],
                    ['主诉问题域', '受访者自报的最主要问题域；推荐者(9-10分)约78%填「无明显问题」'],
                    ['客户人群', '新客=首购≤90天；高价值客户=近12月GMV≥8000元；老客=其余复购客户（互斥）'],
                    ['数据噪声', '渠道月度样本量小（O2O/线下门店月均<10份）的分渠道NPS仅作方向参考'],
                ], [18, 100])
    wb.save(os.path.join(ATT, '附件01_全渠道CX调研明细.xlsx'))

    # ---------- 附件02 客服工单 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    hdr = ['工单号', '受理日期', '渠道', '品类', '客户人群', '问题域', '子类标签',
           '首响时长h', '解决时长h', '工单CSAT(1-5)', '是否解决', '处理备注']
    write_table(wb, '工单明细', '2025-10~2026-03客服工单问题分类明细',
                hdr, tickets, [20, 12, 20, 10, 11, 10, 14, 10, 10, 12, 10, 16])
    write_table(wb, '口径说明', '工单数据口径',
                ['项目', '口径'], [
                    ['工单窗口', '2025-10-01~2026-03-31受理的全部工单（全量，非抽样）'],
                    ['问题域', '一线坐席标注+质检复核；存在约5%标注噪声，分析以多源交叉为准'],
                    ['「其他」域', '发票/账户/活动咨询/产品咨询等非五域问题，不计入五域贡献度分解分母'],
                    ['首响时长', '受理到首次人工回复时长（小时）；O2O即时零售为门店POS+私域双通道计时'],
                    ['工单CSAT', '工单关闭后1题1-5分评价；未评价工单按最近一次服务评分回填'],
                    ['是否解决', '「解决」=客户确认或系统判定解决；「否」=超时未结/客户不满意关闭'],
                ], [18, 100])
    wb.save(os.path.join(ATT, '附件02_客服工单问题分类明细.xlsx'))

    # ---------- 附件03 退货与履约异常 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    hdr = ['记录号', '日期', '渠道', '品类', '客户人群', '记录类型', '关联问题域',
           '金额(原币)', '币种', '金额(CNY)', '状态', '备注']
    write_table(wb, '退货与异常明细', '2025-10~2026-03退货与履约异常记录（全量）',
                hdr, returns, [20, 12, 20, 10, 11, 16, 12, 12, 8, 12, 10, 20])
    write_table(wb, '口径说明', '退货异常口径',
                ['项目', '口径'], [
                    ['记录窗口', '2025-10-01~2026-03-31发生的退货/破损赔付/丢件赔付记录（全量）'],
                    ['关联问题域', '由记录类型映射：尺码不符→尺码描述；物流超时/清关取消/丢件→物流时效；价保/比价→价格感知；客服推诿/运费争议→客服响应；破损赔付→履约破损；主观不想要/拍错/配件缺失→其他'],
                    ['金额口径', '退货退款或赔付金额；海外渠道为原币+按2025-10均值折算CNY（USD7.10/EUR7.80/MXN0.41）'],
                    ['状态', '已完成=退款/赔付到账；处理中=流程未结'],
                    ['噪声声明', '「退货-拍错尺码」为客户自身原因，与「尺码描述不符」严格区分'],
                ], [18, 100])
    wb.save(os.path.join(ATT, '附件03_退货与履约异常明细.xlsx'))

    # ---------- 附件04 差评与VOC评论 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    hdr = ['评论编号', '日期', '渠道', '品类', '客户人群', '星级(1-5)',
           '问题域标签', '评论摘要', '有用数']
    write_table(wb, '评论明细', '2025-10~2026-03差评与VOC评论抽样（问题导向分层抽样）',
                hdr, reviews, [20, 12, 20, 10, 11, 10, 12, 52, 10])
    write_table(wb, '口径说明', '评论抽样口径',
                ['项目', '口径'], [
                    ['抽样方式', '问题导向分层抽样：优先抽取1-3星评价，4-5星按10%抽样；月抽样量82~112条'],
                    ['星级', '平台原始星级1-5；部分平台四舍五入为0.5档的已按就近整数归档'],
                    ['问题域标签', '≤3星评论标注最相关问题域（五域或「其他」）；≥4星约82%标「无」'],
                    ['评论摘要', '脱敏截取，不含买家昵称与订单号'],
                    ['与全量关系', '评论为抽样数据，负面声量中评论部分按抽样量计入并在报告中注明口径'],
                ], [18, 100])
    wb.save(os.path.join(ATT, '附件04_差评与VOC评论抽样.xlsx'))

    # ---------- 附件05 归因模型与分析口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['AR-01', '分析窗口与季度口径',
         '复盘期=2026Q1（2026-01-01~03-31）；环比基线=2025Q4（2025-10-01~12-31）。连续下滑判定=2026-01→02→03月度NPS/CSAT逐月走低且Q1均值低于Q4均值。',
         '月度值按自然月归集；季度值=当季月度样本池化（非月度均值再平均）'],
        ['AR-02', '核心指标口径',
         'NPS=%推荐者(9-10)-%贬损者(0-6)，分母=当期有效调研样本；CSAT=整体满意度1-5分均值；域得分=五域各自1-5分均值。',
         '全部指标可由附件01调研明细直接复算'],
        ['AR-03', '负面声量口径',
         '域d的Q1负面声量=①差评评论数（星级≤3且问题域=d）+②问题域工单数（附件02，问题域=d）+③退货/履约异常记录数（附件03，关联问题域=d）。分母=五域合计；「其他」域不计入分解但单独列示。',
         '三类来源等权计数；评论为抽样数据已按抽样口径计入'],
        ['AR-04', '恶化幅度口径',
         '域恶化幅度m_d=该域得分2025Q4均值-2026Q1均值（正值=恶化）。分渠道/品类/人群时，先按维度键过滤调研样本再分别取Q4/Q1均值。',
         '域得分为1-5整数评分，池化均值保留3位小数'],
        ['AR-05', '贡献度分解公式',
         '声量占比s_d=域d负面声量÷五域合计；原始贡献raw_d=s_d×m_d；贡献度C_d=raw_d÷Σraw×100%。贡献度合计=100%。',
         '该公式度量「问题声量×感知恶化」对整体下滑的解释份额，为归因排序唯一依据'],
        ['AR-06', '矩阵归因口径',
         '对渠道/品类/人群三个维度分别构建「键×问题域」矩阵：单元格=Q1负面声量数、域恶化幅度（Q4→Q1）、单元归因热度=（单元声量÷总声量）×单元恶化幅度。归因热点=单元热度Top3且声量≥30。',
         '热度用于定位根因落点（渠道×域、品类×域、人群×域组合），不改变域级贡献度结论'],
        ['AR-07', '根因判定与建议映射',
         '头部根因=贡献度Top3问题域；每域取渠道/品类/人群矩阵中热度Top2单元作为根因定位证据。改进建议按「责任部门+可核查KPI+明确时限」三要素输出，责任部门映射：物流时效→供应链中心/海外运营中心；尺码描述→商品中心/内容运营；客服响应→客服运营中心；价格感知→价格运营/品牌市场中心；履约破损→仓储履约中心/O2O运营。',
         '建议时限以2026-04-30前完成整改、2026-05-31前达标验收为默认窗口，可按严重度提前'],
        ['AR-08', '数据质量与干扰项',
         '干扰项须排除：①大促节点（2026年货节1/10-2/17、38节3/8-3/10）对客服响应域的脉冲影响需在归因中单列说明；②汇率波动（USD/CNY7.10、EUR/CNY7.80、MXN/CNY0.41为2025-10均值锚）影响价格感知但非根因本身；③渠道结构变化（Q1 TikTok占比上升）不改变域级结论。',
         '样本量小的单元格（n<15）仅作方向参考，不单独作为根因证据'],
    ]
    write_table(wb, '归因模型规则', '贡献度分解与矩阵归因规则AR-01~08',
                ['规则编号', '规则名称', '规则正文', '执行说明'], rules, [12, 20, 100, 30])
    write_table(wb, '维度字典', '分析维度字典',
                ['维度', '键值', '说明'], [
                    ['渠道', '；'.join(CH_NAME), '全渠道12个：Amazon US/DE/UK、Shopify独立站、TikTok Shop US/UK、Mercado Libre MX、天猫官方旗舰店、京东自营/POP、微信小程序私域、O2O即时零售、线下门店(SH-S01/CD-S01)'],
                    ['品类', '；'.join(CAT_NAME), '六大品类：婴儿出行（婴儿车/安全座椅/提篮）、纸尿裤、喂养辅食（奶瓶/辅食机/吸管杯）、家居床品（床品套/护脊床垫/隔尿垫）、洗护耗材（洗发沐浴/湿巾/护臀膏）、玩具早教（积木/sensory球）'],
                    ['人群', '；'.join(SEGMENTS), '新客=首购≤90天；老客=首购>90天且非高价值；高价值客户=近12月GMV≥8000元（互斥分段）'],
                    ['问题域', '；'.join(DOMAINS), '物流时效/尺码描述/客服响应/价格感知/履约破损；「其他」为非五域问题不计入分解'],
                ], [10, 60, 90])
    write_table(wb, '子类标签字典', '问题域子类标签',
                ['问题域', '子类标签'],
                [[d, '；'.join(SUBTAG[d])] for d in DOMAINS + ['其他']], [12, 100])
    wb.save(os.path.join(ATT, '附件05_归因模型与分析口径.xlsx'))


# ============================================================
# 主流程
# ============================================================
def main():
    surveys = generate_surveys()
    tickets = generate_tickets()
    returns = generate_returns()
    reviews = generate_reviews()
    agg = compute_survey_agg(surveys)
    voice, detail = compute_voice(tickets, returns, reviews)

    # 域级恶化幅度与贡献度
    decline = {d: round(agg['domain_means'][('Q4', 'all', 'ALL', d)]
                        - agg['domain_means'][('Q1', 'all', 'ALL', d)], 3)
               for d in DOMAINS}
    voice_q1 = {d: voice.get(('Q1', 'all', 'ALL', d), 0) for d in DOMAINS}
    voice_q4 = {d: voice.get(('Q4', 'all', 'ALL', d), 0) for d in DOMAINS}
    contrib_rows, ranking, raw_total, total_voice = contribution(decline, voice_q1)

    # 矩阵单元（渠道/品类/人群 × 域）：声量+恶化幅度+热度
    matrix_cells = {}
    top_cells = {}
    for dim, keys in [('ch', CH_NAME), ('cat', CAT_NAME), ('seg', SEGMENTS)]:
        cells = []
        for key in keys:
            for d in DOMAINS:
                v = voice.get(('Q1', dim, key, d), 0)
                m4 = agg['domain_means'].get(('Q4', dim, key, d), 0)
                m1 = agg['domain_means'].get(('Q1', dim, key, d), 0)
                dec = round(m4 - m1, 3)
                heat = round((v / total_voice) * dec, 5) if total_voice else 0
                cells.append({'key': key, 'domain': d, 'voice': v,
                              'decline': dec, 'heat': heat})
        matrix_cells[dim] = cells
        top_cells[dim] = sorted(cells, key=lambda c: -c['heat'])[:6]

    generate_attachments(surveys, tickets, returns, reviews, agg, voice, detail)

    # 交付物（在主流程后构建，先生成底表数据）
    wb = build_deliverable(surveys, tickets, returns, reviews, agg, voice,
                           contrib_rows, ranking, matrix_cells, top_cells,
                           decline, voice_q1, voice_q4)
    out = os.path.join(DEL, '2026Q1客户体验根因复盘与改进建议报告.xlsx')
    wb.save(out)

    stats = build_stats(surveys, tickets, returns, reviews, agg, voice,
                        contrib_rows, ranking, matrix_cells, top_cells,
                        decline, voice_q1, voice_q4)
    with open(os.path.join(HERE, 'stats.json'), 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated: attachments=5 deliverable=1 stats.json')
    print('monthly:', {m: agg['monthly'][m] for m in ALL_MONTHS})
    print('decline:', decline)
    print('voice_q1:', voice_q1, 'total=', total_voice)
    print('contrib:', {d: round(contrib_rows[d]['contrib'] * 100, 2) for d in DOMAINS})
    print('ranking:', ranking)
    for dim in ('ch', 'cat', 'seg'):
        print(f'top {dim}:', [(c['key'], c['domain'], c['voice'], c['decline'], c['heat'])
                              for c in top_cells[dim][:4]])


def build_stats(surveys, tickets, returns, reviews, agg, voice,
                contrib_rows, ranking, matrix_cells, top_cells,
                decline, voice_q1, voice_q4):
    q4 = agg['quarterly']['Q4']
    q1 = agg['quarterly']['Q1']
    q4_nps, q1_nps = q4['nps'], q1['nps']
    q4_csat, q1_csat = q4['csat'], q1['csat']
    return {
        'tid': TID,
        'scenario': '棉朵BloomBaby 2026Q1全渠道NPS/CSAT连续下滑复盘与根因识别',
        'window': {'baseline_q4': '2025-10~2025-12', 'review_q1': '2026-01~2026-03'},
        'dimensions': {'channels': CH_NAME, 'categories': CAT_NAME,
                       'segments': SEGMENTS, 'domains': DOMAINS},
        'sample_sizes': {'survey': SURVEY_N, 'tickets': TICKET_N,
                         'returns': RETURN_N, 'reviews': REVIEW_N},
        'monthly_metrics': {m: agg['monthly'][m] for m in ALL_MONTHS},
        'quarterly_metrics': {
            '2025Q4': {'nps': q4['nps'], 'csat': q4['csat'], 'n': q4['n']},
            '2026Q1': {'nps': q1['nps'], 'csat': q1['csat'], 'n': q1['n']}},
        'domain_decline': decline,
        'domain_voice_q1': voice_q1,
        'domain_voice_q4': voice_q4,
        'contribution': {d: {'voice': contrib_rows[d]['voice'],
                             'share': round(contrib_rows[d]['share'], 4),
                             'decline': contrib_rows[d]['decline'],
                             'raw': round(contrib_rows[d]['raw'], 5),
                             'contrib_pct': round(contrib_rows[d]['contrib'] * 100, 2)}
                         for d in DOMAINS},
        'contribution_ranking': ranking,
        'matrix_top_cells': {dim: top_cells[dim] for dim in ('ch', 'cat', 'seg')},
        'deliverable': '2026Q1客户体验根因复盘与改进建议报告.xlsx',
    }


# ============================================================
# 交付物构建（拆分为独立函数便于维护）
# ============================================================
def build_deliverable(surveys, tickets, returns, reviews, agg, voice,
                      contrib_rows, ranking, matrix_cells, top_cells,
                      decline, voice_q1, voice_q4):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # ---- Sheet1 复盘结论 ----
    ws = wb.create_sheet('复盘结论')
    write_title(ws, '2026Q1全渠道客户体验根因复盘与改进建议报告（棉朵BloomBaby）', 6)
    ws.append(['项目', '数值/结论', '口径说明', '', '', ''])
    style_header(ws, 2, 6)
    q4 = agg['quarterly']['Q4']
    q1 = agg['quarterly']['Q1']
    q4_nps, q1_nps = q4['nps'], q1['nps']
    q4_csat, q1_csat = q4['csat'], q1['csat']
    top3_share = sum(contrib_rows[d]['contrib'] for d in ranking[:3]) * 100
    summary = [
        ['复盘窗口', '2026Q1（2026-01~03）', '环比基线=2025Q4（2025-10~12）', '', '', ''],
        ['NPS走势', f'Q4均值{q4_nps:.1f} → Q1均值{q1_nps:.1f}（{q1_nps-q4_nps:+.1f}）；月度连续下滑',
         f"分母=当期有效调研样本（Q4={q4['n']}份/Q1={q1['n']}份）", '', '', ''],
        ['CSAT走势', f'Q4均值{q4_csat:.2f} → Q1均值{q1_csat:.2f}（{q1_csat-q4_csat:+.2f}）',
         '整体满意度1-5分均值', '', '', ''],
        ['头部根因域', '；'.join([f"{i+1}.{d}({contrib_rows[d]['contrib']*100:.1f}%)"
                                 for i, d in enumerate(ranking[:3])]),
         '贡献度=负面声量占比×域恶化幅度归一化（AR-05）', '', '', ''],
        ['核心结论', f'体验下滑由五大问题域叠加驱动，头部三域合计贡献约{top3_share:.0f}%',
         '详见「贡献度分解」Sheet', '', '', ''],
        ['改进主线', 'P0物流时效（EU清关+大件时效）、P1尺码描述（换版同步）、P1客服响应（排班回补+热线渠道兜底）',
         '详见「根因与改进建议」Sheet', '', '', ''],
    ]
    for r in summary:
        ws.append(r)
    autowidth(ws, [14, 62, 42, 4, 4, 4])
    wrap_all(ws, min_row=3)

    # ---- Sheet2 指标趋势 ----
    ws = wb.create_sheet('指标趋势')
    write_title(ws, '月度NPS/CSAT趋势与季度对比（2025-10~2026-03）', 8)
    ws.append(['月份', '调研样本量', 'NPS', 'CSAT', '推荐者%', '贬损者%', '环比NPS变化', '备注'])
    style_header(ws, 2, 8)
    notes = {'2025-11': '双11大促月', '2025-12': '圣诞季', '2026-01': '年货节(1/10-2/17)',
             '2026-02': '年货节尾声', '2026-03': '38节(3/8-3/10)前'}
    for i, m in enumerate(ALL_MONTHS):
        a = agg['monthly'][m]
        ws.append([m, a['n'], a['nps'], a['csat'],
                   f"{a['promoters']/a['n']*100:.1f}%", f"{a['detractors']/a['n']*100:.1f}%",
                   (f'=C{i+3}-C{i+2}' if i > 0 else '-'), notes.get(m, '')])
    q4row = len(ALL_MONTHS) + 3
    q1row = q4row + 1
    ws.append(['2025Q4均值', q4['n'], q4['nps'], q4['csat'], '', '', '', '基线'])
    ws.append(['2026Q1均值', q1['n'], q1['nps'], q1['csat'], '', '',
               f'=C{q1row}-C{q4row}', '复盘期·连续下滑'])
    autowidth(ws, [12, 12, 8, 8, 10, 10, 12, 24])
    wrap_all(ws, min_row=2)

    # 分渠道NPS趋势
    ws2 = wb.create_sheet('渠道NPS趋势')
    key_ch = ['Amazon DE', 'Amazon UK', 'Shopify 独立站', 'Amazon US',
              'TikTok Shop US', 'TikTok Shop UK', '天猫官方旗舰店', '微信小程序私域',
              'O2O 即时零售', 'Mercado Libre MX', '京东自营/POP']
    write_title(ws2, '重点渠道月度NPS（渠道月样本量见数据底表）', len(ALL_MONTHS) + 2)
    ws2.append(['渠道'] + ALL_MONTHS + ['Q4→Q1变化'])
    style_header(ws2, 2, len(ALL_MONTHS) + 2)
    for ch in key_ch:
        vals = [agg['channel_monthly'].get((m, ch), {}).get('nps') for m in ALL_MONTHS]
        q4v = mean([v for v in vals[:3] if v is not None])
        q1v = mean([v for v in vals[3:] if v is not None])
        ws2.append([ch] + vals + [round(q1v - q4v, 1)])
    autowidth(ws2, [20] + [9] * (len(ALL_MONTHS) + 1))
    wrap_all(ws2, min_row=2)

    # ---- Sheet3 贡献度分解 ----
    ws = wb.create_sheet('贡献度分解')
    write_title(ws, '五大问题域贡献度分解（AR-05：声量占比×恶化幅度归一化）', 9)
    ws.append(['问题域', 'Q1负面声量', '声量占比', '域均分2025Q4', '域均分2026Q1',
               '恶化幅度', '原始贡献', '贡献度占比', '贡献度排名'])
    style_header(ws, 2, 9)
    n_dom = len(DOMAINS)
    for i, d in enumerate(DOMAINS):
        rr = i + 3
        ws.append([d, contrib_rows[d]['voice'],
                   f'=B{rr}/$B${n_dom+3}',
                   round(agg['domain_means'][('Q4', 'all', 'ALL', d)], 3),
                   round(agg['domain_means'][('Q1', 'all', 'ALL', d)], 3),
                   f'=D{rr}-E{rr}', f'=C{rr}*F{rr}',
                   f'=G{rr}/$G${n_dom+3}',
                   f'=RANK(H{rr},$H$3:$H${n_dom+2})'])
        ws.cell(row=rr, column=3).number_format = '0.0%'
        ws.cell(row=rr, column=8).number_format = '0.0%'
    tr = n_dom + 3
    ws.append(['合计', f'=SUM(B3:B{tr-1})', f'=SUM(C3:C{tr-1})', '', '',
               f'=SUM(F3:F{tr-1})', f'=SUM(G3:G{tr-1})', f'=SUM(H3:H{tr-1})', ''])
    style_header(ws, tr, 9)
    # 声量环比附表
    ws.append([])
    ws.append(['问题域', '2025Q4负面声量', '2026Q1负面声量', '声量环比变化', 'Q1声量占比'])
    style_header(ws, tr + 2, 5)
    vrows = tr + 3
    for i, d in enumerate(DOMAINS):
        q4v = voice_q4[d]
        q1v = contrib_rows[d]['voice']
        ws.append([d, q4v, q1v, f'=C{vrows+i}-B{vrows+i}',
                   f'=C{vrows+i}/$C${vrows+n_dom-1}'])
        ws.cell(row=vrows + i, column=5).number_format = '0.0%'
    autowidth(ws, [12, 12, 10, 14, 14, 10, 10, 12, 12])
    wrap_all(ws, min_row=2)

    # ---- Sheet4 数据底表（矩阵公式数据源） ----
    ws = wb.create_sheet('数据底表')
    write_title(ws, '矩阵归因数据底表（维度×问题域：Q1声量+Q4/Q1域均分）', 6)
    ws.append(['维度', '键', '问题域', 'Q1负面声量', '域均分2025Q4', '域均分2026Q1'])
    style_header(ws, 2, 6)
    r = 3
    dim_ranges = {}
    for dim_name, dim_key, keys in [('渠道', 'ch', CH_NAME), ('品类', 'cat', CAT_NAME),
                                    ('人群', 'seg', SEGMENTS)]:
        start = r
        for key in keys:
            for d in DOMAINS:
                v = voice.get(('Q1', dim_key, key, d), 0)
                q4m = agg['domain_means'].get(('Q4', dim_key, key, d), 0)
                q1m = agg['domain_means'].get(('Q1', dim_key, key, d), 0)
                ws.cell(row=r, column=1, value=dim_name)
                ws.cell(row=r, column=2, value=key)
                ws.cell(row=r, column=3, value=d)
                ws.cell(row=r, column=4, value=v)
                ws.cell(row=r, column=5, value=round(q4m, 3))
                ws.cell(row=r, column=6, value=round(q1m, 3))
                r += 1
        dim_ranges[dim_name] = (start, r - 1)
    autowidth(ws, [8, 22, 10, 12, 13, 13])
    wrap_all(ws, min_row=2)

    # ---- Sheet5/6/7 三维矩阵（SUMIFS/AVERAGEIFS 公式联动底表） ----
    dim_meta = {
        '渠道': ('ch', CH_NAME, dim_ranges['渠道'], '渠道×问题域归因矩阵'),
        '品类': ('cat', CAT_NAME, dim_ranges['品类'], '品类×问题域归因矩阵'),
        '人群': ('seg', SEGMENTS, dim_ranges['人群'], '人群×问题域归因矩阵'),
    }
    matrix_sheets = {}
    for dim_name, (dim_key, keys, (r0, r1), title) in dim_meta.items():
        ws = wb.create_sheet(f'{dim_name}归因矩阵')
        tr = len(keys) + 3
        write_title(ws, f'{title}（2026Q1负面声量 / 域恶化幅度 / 单元归因热度）', 14)
        # 表头：键 + 5域声量 + 5域恶化 + 3个汇总列
        ws.append([dim_name] + [f'{d}·声量' for d in DOMAINS]
                  + [f'{d}·恶化' for d in DOMAINS]
                  + ['声量合计', '加权恶化幅度', '归因热度合计'])
        style_header(ws, 2, 14)
        hot_fill = PatternFill('solid', fgColor='FCE4D6')
        for i, key in enumerate(keys):
            rr = i + 3
            ws.cell(row=rr, column=1, value=key)
            for j, d in enumerate(DOMAINS):
                # 声量 SUMIFS（域名以字面量作criteria）
                ws.cell(row=rr, column=2 + j, value=(
                    f"=SUMIFS('数据底表'!$D${r0}:$D${r1},'数据底表'!$A${r0}:$A${r1},\"{dim_name}\","
                    f"'数据底表'!$B${r0}:$B${r1},$A{rr},'数据底表'!$C${r0}:$C${r1},\"{d}\")"))
                # 恶化幅度 = Q4均分 - Q1均分（AVERAGEIFS差值）
                ws.cell(row=rr, column=7 + j, value=(
                    f"=AVERAGEIFS('数据底表'!$E${r0}:$E${r1},'数据底表'!$A${r0}:$A${r1},\"{dim_name}\","
                    f"'数据底表'!$B${r0}:$B${r1},$A{rr},'数据底表'!$C${r0}:$C${r1},\"{d}\")"
                    f"-AVERAGEIFS('数据底表'!$F${r0}:$F${r1},'数据底表'!$A${r0}:$A${r1},\"{dim_name}\","
                    f"'数据底表'!$B${r0}:$B${r1},$A{rr},'数据底表'!$C${r0}:$C${r1},\"{d}\")"))
            # L=声量合计 M=加权恶化幅度 N=归因热度合计（=Σ声量×恶化/总声量）
            ws.cell(row=rr, column=12, value=f'=SUM(B{rr}:F{rr})')
            ws.cell(row=rr, column=13, value=(
                f'=SUMPRODUCT(B{rr}:F{rr},G{rr}:K{rr})/MAX(1,L{rr})'))
            ws.cell(row=rr, column=14, value=(
                f'=SUMPRODUCT(B{rr}:F{rr},G{rr}:K{rr})/$L${tr}'))
        # 合计行
        ws.cell(row=tr, column=1, value='合计')
        for j in range(5):
            ws.cell(row=tr, column=2 + j, value=f'=SUM({chr(66+j)}3:{chr(66+j)}{tr-1})')
            ws.cell(row=tr, column=7 + j, value='')
        ws.cell(row=tr, column=12, value=f'=SUM(L3:L{tr-1})')
        ws.cell(row=tr, column=13, value='')
        ws.cell(row=tr, column=14, value=f'=SUM(N3:N{tr-1})')
        style_header(ws, tr, 14)
        autowidth(ws, [22] + [10] * 10 + [12, 12, 12, 14])
        wrap_all(ws, min_row=2)
        # 热点单元格标色（声量≥30且恶化≥0.3）
        for c in matrix_cells[dim_key]:
            if c['voice'] >= 30 and c['decline'] >= 0.3:
                # 定位行列
                ki = keys.index(c['key'])
                di = DOMAINS.index(c['domain'])
                ws.cell(row=ki + 3, column=2 + di).fill = hot_fill
        matrix_sheets[dim_name] = ws

    # ---- Sheet8 根因与改进建议 ----
    ws = wb.create_sheet('根因与改进建议')
    write_title(ws, '头部根因排序与跨部门改进建议（AR-07映射）', 7)
    ws.append(['根因域', '贡献度', '表象', '根因定位（矩阵热点证据）', '责任部门', 'KPI', '时限'])
    style_header(ws, 2, 7)
    rec_map = {
        '物流时效': ('供应链中心+海外运营中心',
                     'EU渠道物流域差评率≤8%；清关一次通过率≥95%；婴儿出行大件履约时效中位≤18天',
                     '2026-04-30整改 / 2026-05-31验收'),
        '尺码描述': ('商品中心+内容运营中心',
                     '纸尿裤尺码不符退货率≤3%；换版SKU详情页尺码表更新覆盖率100%；知识库尺码条目同步率100%',
                     '2026-04-15整改 / 2026-04-30验收'),
        '客服响应': ('客服运营中心',
                     '全渠道首响中位≤4h；热线渠道(小程序/O2O/MX/门店)在线覆盖≥90%；工单CSAT≥4.0',
                     '2026-04-10排班回补 / 2026-05-15达标'),
        '价格感知': ('价格运营中心+品牌市场中心',
                     'Amazon EU/UK到手价指数环比稳定；跨渠道同款价差≤8%；价保处理时效≤24h',
                     '2026-05-15整改 / 2026-05-31验收'),
        '履约破损': ('仓储履约中心+O2O运营中心',
                     'O2O即时零售破损赔付率≤0.8%；大件加固包装覆盖率100%；破损退货率环比-30%',
                     '2026-04-30整改 / 2026-05-31验收'),
    }
    symptom = {
        '物流时效': '「物流慢/清关延误/未收到」类负面反馈激增，物流域得分跌幅最大',
        '尺码描述': '「尺码不符/详情页标注混乱」集中在换版SKU与新客',
        '客服响应': '「首响超时/转人工难」集中在私域与即时零售热线渠道',
        '价格感知': '「涨价/比价流失/价保被拒」集中在Amazon EU与MX',
        '履约破损': '「包装破损/商品损坏」集中在O2O即时配送与京东大件',
    }
    for rank_i, d in enumerate(ranking):
        # 取该域 Top2 热点单元（跨三维度）
        cells = []
        for dim in ('ch', 'cat', 'seg'):
            for c in matrix_cells[dim]:
                if c['domain'] == d:
                    cells.append((dim, c))
        cells.sort(key=lambda x: -x[1]['heat'])
        evid = '；'.join([f"{ {'ch':'渠道','cat':'品类','seg':'人群'}[dim] }:{c['key']}"
                          f"(声量{c['voice']}/恶化{c['decline']:.2f})"
                          for dim, c in cells[:2]])
        dept, kpi, ddl = rec_map[d]
        ws.append([d, f"{contrib_rows[d]['contrib']*100:.1f}%（第{rank_i+1}）",
                   symptom[d], evid, dept, kpi, ddl])
    autowidth(ws, [10, 14, 40, 56, 22, 56, 26])
    wrap_all(ws, min_row=2)

    # ---- Sheet9 数据口径与局限 ----
    ws = wb.create_sheet('数据口径与局限')
    write_title(ws, '数据口径、干扰项与局限说明', 3)
    ws.append(['项目', '说明', ''])
    style_header(ws, 2, 3)
    calibers = [
        ['分析窗口', '复盘期2026Q1（1-3月）；基线2025Q4（10-12月）；月度样本142~178份调研，工单/退货全量，评论分层抽样82~112条/月'],
        ['指标口径', 'NPS=推荐者(9-10)-贬损者(0-6)；CSAT=整体满意度1-5均值；域恶化幅度=Q4均值-Q1均值（池化）'],
        ['负面声量', '工单+差评(≤3星)+退货异常三源等权计数；「其他」域不计入五域分解分母；评论为抽样口径'],
        ['贡献度公式', 'C_d=(声量占比_d×恶化幅度_d)/Σ(声量占比×恶化幅度)×100%（AR-05）'],
        ['干扰项-年货节', '2026年货节(1/10-2/17)推高客服工单量与首响时长，已在客服响应域归因中单列；不改变域级排序'],
        ['干扰项-汇率', 'EUR/USD/MXN价格波动传导至Amazon EU/UK与MX价格感知，属外生因素但非根因本身'],
        ['干扰项-渠道结构', 'Q1 TikTok Shop占比上升，其尺码/价格域表现优于Amazon EU，不扭曲域级结论'],
        ['样本量局限', 'O2O即时零售、线下门店月调研样本<10份，分渠道NPS仅作方向参考；矩阵单元n<15不单独作为根因证据'],
        ['数据血缘', '调研←附件01；工单←附件02；退货异常←附件03；评论←附件04；规则←附件05'],
    ]
    for c in calibers:
        ws.append(c)
    autowidth(ws, [18, 110, 4])
    wrap_all(ws, min_row=2)

    return wb


if __name__ == '__main__':
    main()
