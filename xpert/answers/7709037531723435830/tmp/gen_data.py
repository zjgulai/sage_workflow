#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037531723435830 归集客户反馈数据（P2 meta_hit=false）
# 场景：棉朵BloomBaby 2026Q1 五渠道 VOC 反馈归集清洗。
# 数据源：客服工单 / 商品评论(Amazon·TikTok·Shopify独立站) / NPS·CSAT调研回收 /
#         社媒论坛公开声量(小红书·微博·Reddit·YouTube) / 线下门店POS·店长反馈
# 漏斗：原始记录 → 跨渠道去重(同人同事件) → 标准化(字段映射+情感与问题分类编码)
#       → 质量校验(无效/垃圾/重复剔除) → 归集台账 + 分类分布统计
# 边界判例：跨渠道重复 / 编码缺失 / 情感混合 / 时间窗外 / 垃圾广告 /
#           渠道内重复 / 系统测试 / 空文本
# 产出：attachments 5份 + deliverables 1份 + tmp/stats.json
import json
import os
import random
import re
import sys
from datetime import date, timedelta

import openpyxl
from openpyxl.styles import Font

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037531723435830'
Q1_START = date(2026, 1, 1)
Q1_END = date(2026, 3, 31)
WINDOW_TXT = '2026-01-01~2026-03-31'

rng = random.Random(20260408)

# ============================================================
# 渠道定义（归集口径：5 个数据源）
# ============================================================
CH = {
    'ticket': {'name': '客服工单', 'prio': 1},
    'review': {'name': '商品评论', 'prio': 2},
    'survey': {'name': 'NPS/CSAT调研', 'prio': 3},
    'social': {'name': '社媒/论坛', 'prio': 4},
    'store': {'name': '门店POS/店长反馈', 'prio': 5},
}
CH_NAME = {k: v['name'] for k, v in CH.items()}
CH_PRIO = {k: v['prio'] for k, v in CH.items()}
CH_ORDER = ['ticket', 'review', 'survey', 'social', 'store']
RAW_TARGET = {'ticket': 190, 'review': 280, 'survey': 160, 'social': 90, 'store': 40}

# ============================================================
# SKU 池（BRAND_BIBLE SKU 族）
# ============================================================
SKUS = {
    'BB-1000': '婴儿车', 'CS-200': '安全座椅', 'MB-300': '安全提篮',
    'NB-DB01': '日用纸尿裤', 'NB-DB02': '夜用纸尿裤', 'FW-80': '婴儿湿巾',
    'BF-150': '奶瓶', 'FM-02': '辅食机', 'SC-250': '吸管杯',
    'BS-4P': '床品四件套', 'CM-90': '护脊床垫', 'MP-60': '隔尿垫',
    'BS-300': '婴儿洗发沐浴露', 'CM-50': '护臀膏', 'TK-100': '早教积木',
    'SW-60': '感统球',
}
SKU_LIST = list(SKUS.keys())

# ============================================================
# 问题分类编码（附件05固化）
# ============================================================
ISSUE = {
    'P01': '物流时效与破损',
    'P02': '描述不符与尺码',
    'P03': '商品质量缺陷',
    'P04': '安全健康',
    'P05': '客服服务',
    'P06': '价格与促销',
    'P07': '退换售后',
    'P08': '咨询与其他',
    'P99': '未分类待复核',
}
ISSUE_ORDER = ['P01', 'P02', 'P03', 'P04', 'P05', 'P06', 'P07', 'P08', 'P99']

# 渠道原始分类标签 → 编码（标准化字段映射的一部分）
LABEL2CODE = {
    '物流时效': 'P01', '物流破损': 'P01', '配送问题': 'P01',
    '尺码描述': 'P02', '描述不符': 'P02', '尺码问题': 'P02',
    '质量问题': 'P03', '商品质量': 'P03', '做工缺陷': 'P03',
    '安全健康': 'P04', '安全隐患': 'P04',
    '客服服务': 'P05', '客服态度': 'P05', '售后服务': 'P05',
    '价格促销': 'P06', '价格问题': 'P06', '优惠活动': 'P06',
    '退换售后': 'P07', '退货退款': 'P07', '换货': 'P07',
    '咨询其他': 'P08', '产品咨询': 'P08', '使用咨询': 'P08', '其他': 'P08',
}
LABEL_POOL = ['物流时效', '尺码描述', '质量问题', '安全健康', '客服服务',
              '价格促销', '退换售后', '咨询其他']

# 关键词 → 编码（有序，先命中先得；用于标签缺失记录的文本编码）
ISSUE_KW = [
    ('P04', ['过敏', '起疹', '红疹', '皮疹', '红肿', '呛咳', '异物', '安全风险',
             '召回', '检测报告', '铅', '邻苯', 'ph值', '材质不合格', '刺激', '不适',
             'rash', 'recall', 'safety', 'lead', 'phthalate', 'choking', 'irritation']),
    ('P03', ['划痕', '开胶', '异味', '掉漆', '失灵', '损坏', '做工', '瑕疵', '发霉',
             '毛刺', '卡住', '漏液', '变形', '开裂', '质量问题', '坏了', '缺页', '漏发',
             'defect', 'broken', 'scratch', 'smell', 'stopped working', 'quality issue']),
    ('P01', ['物流', '快递', '延迟', '破损', '丢件', '未收到', '签收', '派送', '运费险',
             '淋湿', '挤压', 'shipping', 'delivery', 'tracking', 'lost package']),
    ('P02', ['尺码', '偏小', '偏大', '描述', '不符', '颜色', '款式', '页面', '标注',
             '实物', '尺寸', '测量', 'size', 'color', 'not as described', 'fit']),
    ('P07', ['退货', '退款', '换货', '退换', '运费', '到账', '拒收', 'refund',
             'return', 'exchange', 'money back']),
    ('P06', ['价格', '优惠券', '满减', '促销', '折扣', '差价', '结算价', '降价', '价签',
             '活动价', 'price', 'coupon', 'discount', 'sale', 'cheaper']),
    ('P05', ['客服', '态度', '回复', '推诿', '处理进度', '售后', '响应', '主管介入',
             'customer service', 'support', 'response', 'rude']),
    ('P08', ['咨询', '询问', '是否适合', '月龄', '发票', '积分', '会员', '保质期',
             '储存', '规则', '活动', '怎么', '如何', '想买', '求购', '拼单', '渠道',
             '哪里买', '官网', '保修', '维修', '说明书', '求问', '适合', '几个月',
             '推荐', '回购', '满意', '还行', '挺好', '不错', '安利', '种草', '值得',
             'question', 'wondering', 'recommend', 'warranty', 'manual']),
]

# ============================================================
# 情感词表（R-04：正负面词命中判定，含不/没/无否定前缀豁免）
# ============================================================
POS_WORDS = ['好评', '推荐', '满意', '好用', '回购', '五星', '完美', '不错', '物流快',
             '发货快', '包装好', '质量好', '舒服', '划算', '超值', '棒', '赞',
             '很快', 'great', 'perfect', 'love', 'awesome', 'recommend', 'fast shipping',
             'well made', 'would buy', 'excellent', 'happy', 'good quality',
             'fast delivery', 'amazing', 'nice', 'love it']
NEG_WORDS = ['差评', '投诉', '退货', '退款', '破损', '漏液', '坏', '脏', '异味',
             '过敏', '起疹', '卡住', '掉漆', '开胶', '发霉', '短斤少两', '虚假',
             '欺骗', '坑', '失望', '恶劣', '迟迟', '延误', '丢件', '错发', '少发',
             '缺页', '漏发', '推诿', '不符', '偏小', '偏大', '临期', '过期', '很差',
             '太差', '差劲', '物流慢', '配送慢', '太慢', '不满意', '不推荐', '不回',
             '没人管', '没人理', 'awful', 'terrible', 'broken', 'disappointed',
             'refund', 'return', 'rash', 'leak', 'defect', 'wrong item', 'missing',
             'late', 'damaged', 'scam', 'horrible', 'worst', 'never again',
             'frustrat', 'disgusting', 'poor', 'fake', 'expired', 'waste',
             'issue', 'problem']
NEG_PREFIX = ('不', '没', '无', '未')


def _has_word(text, word):
    """子串命中；命中位置前一字符为否定前缀时跳过该次命中。"""
    start = 0
    while True:
        i = text.find(word, start)
        if i < 0:
            return False
        if i == 0 or text[i - 1] not in NEG_PREFIX:
            return True
        start = i + 1


def has_pos(text):
    return any(_has_word(text.lower(), w.lower()) for w in POS_WORDS)


def has_neg(text):
    return any(_has_word(text.lower(), w.lower()) for w in NEG_WORDS)


# ============================================================
# 标准化编码（R-03/R-04/R-05）
# ============================================================
def resolve_issue(rec):
    """问题分类编码：渠道原始标签映射 → 文本关键词 → P99。"""
    label = (rec.get('cat_label') or '').strip()
    if label in LABEL2CODE:
        return LABEL2CODE[label]
    text = (rec.get('text') or '').lower()
    for code, kws in ISSUE_KW:
        if any(k.lower() in text for k in kws):
            return code
    return 'P99'


def sentiment_of(rec):
    """情感编码：MIX(正负词同命中) > NEG > POS > 结构化信号兜底。"""
    text = rec.get('text') or ''
    pos, neg = has_pos(text), has_neg(text)
    if pos and neg:
        return 'MIX'
    if neg:
        return 'NEG'
    if pos:
        return 'POS'
    if rec.get('star') is not None:
        s = rec['star']
        return 'NEG' if s <= 2 else ('NEU' if s == 3 else 'POS')
    if rec.get('nps') is not None:
        n = rec['nps']
        return 'NEG' if n <= 6 else ('NEU' if n <= 8 else 'POS')
    if rec.get('csat') is not None:
        c = rec['csat']
        return 'NEG' if c <= 2 else ('NEU' if c == 3 else 'POS')
    # 结构化信号全缺：工单/门店反馈默认负面，其余中性
    return 'NEG' if rec['ch'] in ('ticket', 'store') else 'NEU'


def d(s):
    return date.fromisoformat(s[:10])


def in_window(dt):
    return Q1_START <= dt <= Q1_END


def rand_date():
    return Q1_START + timedelta(days=rng.randrange(0, 90))


def rand_dt():
    return f"{rand_date().isoformat()} {rng.randrange(8, 22):02d}:{rng.randrange(0, 60):02d}"


def cust_id():
    return f'K-{rng.randrange(1001, 1400)}'


def oid():
    return f'SO-{rng.randrange(80000, 99999)}'


def label_of(code):
    """编码 → 渠道原始分类标签（取 LABEL_POOL 中首个映射标签）。"""
    return next(k for k, v in LABEL2CODE.items() if v == code and k in LABEL_POOL)


# ============================================================
# 文本模板池（按问题编码组织）
# ============================================================
TICKET_TEXT = {
    'P01': ['订单{oid}物流显示签收但未收到货，要求核查物流轨迹并尽快补发',
            '快递外包装严重挤压，怀疑内件破损，要求拍照留证后退换',
            '物流信息停滞{n}天未更新，催促尽快发货',
            '包裹被淋湿，内件{sku}疑似受潮，要求检测处理',
            '派送延误导致错过收货时间，要求说明赔付方案'],
    'P02': ['商品尺码与详情页标注不符，实际偏小一码，要求退换',
            '实物颜色与页面展示不一致，要求说明差异原因',
            '商品材质与描述宣传不符，要求退一赔三',
            '尺寸实测与页面标注差异较大，无法正常使用'],
    'P03': ['收到商品表面有划痕，要求退换并补偿',
            '{sku}功能按键失灵，无法正常使用，要求换货',
            '商品做工粗糙，边缘毛刺较多，存在安全隐患',
            '收到商品有明显异味，怀疑材质问题，要求检测',
            '商品开胶脱落，使用两周即出现质量问题'],
    'P04': ['宝宝使用后臀部出现红疹，怀疑过敏，要求检测报告并赔偿',
            '发现商品内有异物，存在安全风险，要求召回检测',
            '对商品材质检测报告存疑，要求出示第三方检测证明',
            '宝宝接触后出现呛咳不适，怀疑材质不合格，要求停用退款'],
    'P05': ['客服{n}小时未回复，处理进度不明，要求升级处理',
            '客服态度恶劣且推卸责任，要求主管介入',
            '退换货申请被客服以各种理由拒绝，要求主管处理',
            '多次联系客服未得到有效解决方案，要求正式回复'],
    'P06': ['大促价格与结算价不一致，要求退还差价',
            '优惠券页面显示可用但结算时无法使用，要求解释',
            '满减凑单规则与页面宣传不符，多付差价要求退还',
            '商品活动价高于日常售价，质疑促销真实性'],
    'P07': ['退货运费承担方存在争议，要求平台介入判定',
            '退款已申请{n}天仍未到账，要求尽快处理',
            '换货流程繁琐，要求直接退款处理',
            '拒收后退款进度缓慢，要求加急到账'],
    'P08': ['咨询{sku}是否适合{age}月龄宝宝使用',
            '咨询发票抬头如何填写及开票时效',
            '询问会员积分兑换规则与有效期',
            '咨询商品保质期与储存方式'],
}

REVIEW_TEXT = {
    'P01': [('物流速度很快，两天就到了，包装也完好', 5),
            ('快递给力，物流信息更新及时', 5),
            ('物流慢了快一周，着急用有点难受', 2),
            ('包裹破损严重，外箱都压瘪了，里面东西也受影响', 1),
            ('派送员态度一般，包裹放驿站也不通知', 3),
            ('显示签收但实际没收到，联系客服说再等等', 1),
            ('物流还可以，就是包装有点挤压', 3)],
    'P02': [('尺码偏小，建议拍大一码', 2),
            ('颜色跟图片有色差，实物偏暗', 2),
            ('实物比描述图小一圈，尺码不太准', 2),
            ('尺码标准，宝宝穿着合适', 5),
            ('面料和详情页描述一致，质量靠谱', 4),
            ('尺码偏大，退了换了一件才合适', 3),
            ('颜色和图片差不多，满意', 4)],
    'P03': [('做工精细，没有瑕疵，用着放心', 5),
            ('收到有异味，通风几天才散掉', 2),
            ('表面有划痕，质检不过关吧', 2),
            ('用着很顺手，做工不错', 4),
            ('用了两周就开胶了，质量堪忧', 1),
            ('边角有毛刺，不太放心给宝宝用', 2),
            ('质感很好，没发现质量问题', 5)],
    'P04': [('给宝宝用很安心，材质看着安全', 5),
            ('宝宝用了之后起疹子了，已停用', 1),
            ('材质挺放心的，检测报告也看了', 4),
            ('检测报告看着不太对劲，建议核实', 2),
            ('没有异味，宝宝接受度很高', 5),
            ('孩子用了之后呛咳了一次，有点担心', 2)],
    'P05': [('客服回复很快，问题解决得很到位', 5),
            ('客服态度差，问题推来推去没人管', 1),
            ('售后处理效率可以', 4),
            ('客服一直不回消息，体验很差', 1),
            ('客服态度还行，就是解决慢了点', 3)],
    'P06': [('价格合理，活动价很划算', 5),
            ('优惠券用不了，找客服也不理', 2),
            ('满减凑单规则太坑，差点被套路', 2),
            ('比别家便宜，性价比高', 4),
            ('价格偏高，等降价再考虑', 3),
            ('页面写有赠品，实际没有，虚假宣传', 1)],
    'P07': [('退货流程简单，退款很快到账', 5),
            ('退款拖了半个月才到账，太慢了', 2),
            ('换货很方便，售后态度不错', 4),
            ('退货运费还要自己出，说不过去', 2),
            ('售后响应快，问题处理及时', 5)],
    'P08': [('会推荐给需要的宝妈朋友', 5),
            ('一般般，看个人需求', 3),
            ('质量可以，会回购', 5),
            ('还行吧，没有惊喜也没有失望', 3),
            ('挺满意的，物流也快', 4),
            ('还可以，符合预期', 4)],
}

SOCIAL_TEXT = {
    'P01': ['棉朵{sku}物流也太慢了吧，等了一个多星期',
            '吐槽下棉朵快递，签收了但包裹不见了',
            'shipping took forever, still waiting for my order'],
    'P02': ['棉朵{sku}尺码标注有问题吗？实物比图小一圈',
            'color looks different from the listing photos',
            '棉朵这款{sku}尺寸怎么量的，和页面标的不一样'],
    'P03': ['棉朵{sku}用了两周就开胶，质量堪忧',
            '收到的棉朵{sku}有划痕，质检是摆设吗',
            'defective product, stopped working after a week'],
    'P04': ['棉朵{sku}宝宝用了起疹子了，有没有同款宝妈',
            'worried about material safety of this {sku}'],
    'P05': ['棉朵客服是机器人吗？问题推来推去',
            'customer service never replies to my emails'],
    'P06': ['棉朵满减规则看不懂，凑单差点踩坑',
            'price went UP during the sale?? scam'],
    'P07': ['棉朵退货运费凭什么自己出，太离谱',
            'refund took 3 weeks, terrible experience'],
    'P08': ['求问棉朵{sku}适合几个月的宝宝用',
            '有人买过棉朵{sku}吗，质量怎么样，求推荐',
            'wondering if this is worth it for a newborn'],
}

STORE_TEXT = {
    'P01': ['顾客反馈{sku}快递破损，要求门店协助退换',
            '顾客反映物流延迟超一周，情绪激动要求解释',
            '顾客反馈包裹丢件，已联系快递核查'],
    'P02': ['顾客反馈{sku}尺码与吊牌标注不一致，要求退换',
            '顾客反映实物颜色与陈列样品有差异',
            '顾客咨询尺码表，反馈页面标注与实物不符'],
    'P03': ['顾客反馈{sku}表面有划痕瑕疵，要求退换',
            '顾客反映{sku}功能失灵，当场要求换货',
            '顾客反馈商品异味明显，要求检测'],
    'P04': ['顾客反馈宝宝使用{sku}后皮肤不适，要求查看检测报告',
            '顾客反映{sku}疑似有毛刺，存在安全隐患'],
    'P05': ['顾客投诉线上客服推诿，要求门店协助处理',
            '顾客反映售后客服响应慢，要求店长介入'],
    'P06': ['顾客反映门店价签与线上活动价不一致',
            '顾客对满减规则有疑问，要求解释'],
    'P07': ['顾客反馈线上退货退款迟迟未到账',
            '顾客要求办理换货，流程繁琐不满'],
    'P08': ['顾客咨询{sku}是否适合新生儿使用',
            '顾客咨询保修政策与维修网点'],
}

SURVEY_TEXT = {
    'P01': ['物流太慢了，等了很久才收到', '快递包装破损，东西也受影响',
            '物流还行，就是慢了点'],
    'P02': ['尺码和描述不太符', '颜色和图片有差异', '尺码挺准的'],
    'P03': ['产品质量很好', '收到有划痕，质量一般', '做工不错'],
    'P04': ['宝宝用了没有不适', '担心材质安全，希望有检测报告'],
    'P05': ['客服态度很好', '客服回复太慢了', '售后处理及时'],
    'P06': ['价格有点贵', '活动价很划算', '优惠券用不了'],
    'P07': ['退货退款很方便', '退款太慢了', '换货流程太复杂'],
    'P08': ['整体满意，会推荐', '还行吧', '挺好的'],
}


# ============================================================
# 记录构造
# ============================================================
def new_rec(ch, rid, cust=None):
    return dict(rid=rid, ch=ch, cust=cust if cust is not None else cust_id(),
                t=rand_dt(), sku=rng.choice(SKU_LIST), cat_label='', text='',
                star=None, nps=None, csat=None, helpful=None,
                platform='', store='', batch='', flags=[], btag='', cluster='')


def gen_tickets():
    recs = []
    ch_in = ['天猫', '京东', '抖音', '小程序', '门店', '黑猫投诉', 'Amazon US',
             'Shopify独立站', 'TikTok Shop US']
    codes = ['P01', 'P02', 'P03', 'P04', 'P05', 'P06', 'P07', 'P08']
    weights = [0.15, 0.14, 0.15, 0.07, 0.12, 0.09, 0.11, 0.17]
    for i in range(RAW_TARGET['ticket']):
        code = rng.choices(codes, weights=weights, k=1)[0]
        r = new_rec('ticket', f'GD-{i + 1:04d}')
        r['cat_label'] = label_of(code)
        r['text'] = rng.choice(TICKET_TEXT[code]).format(
            oid=oid(), n=rng.randrange(2, 9), sku=SKUS[r['sku']],
            age=rng.randrange(1, 12))
        r['csat'] = rng.choice([1, 2, 3, 4, 5, None])
        r['platform'] = rng.choice(ch_in)
        recs.append(r)
    return recs


def gen_reviews():
    recs = []
    plats = ['Amazon US', 'Amazon DE', 'Amazon UK', 'TikTok Shop US',
             'TikTok Shop UK', 'Shopify独立站']
    codes = ['P01', 'P02', 'P03', 'P04', 'P05', 'P06', 'P07', 'P08']
    weights = [0.16, 0.15, 0.16, 0.06, 0.10, 0.09, 0.10, 0.18]
    for i in range(RAW_TARGET['review']):
        code = rng.choices(codes, weights=weights, k=1)[0]
        text, star = rng.choice(REVIEW_TEXT[code])
        r = new_rec('review', f'PL-{i + 1:04d}')
        r['platform'] = rng.choice(plats)
        r['text'] = text
        r['star'] = star if rng.random() > 0.10 else None  # 10% 缺星级
        r['helpful'] = rng.randrange(0, 60)
        if rng.random() < 0.85:
            r['cat_label'] = label_of(code)
        r['t'] = f"{rand_date().isoformat()} {rng.randrange(0, 24):02d}:{rng.randrange(0, 60):02d}"
        recs.append(r)
    return recs


def gen_surveys():
    recs = []
    batches = ['2026-01月度回访', '2026-02月度回访', '2026-03月度回访',
               '发货后7天触达', '退货后回访', '大促后回访']
    ch_in = ['天猫', '京东', '抖音', '小程序', '门店', '独立站', 'Amazon US',
             'TikTok Shop US']
    for i in range(RAW_TARGET['survey']):
        r = new_rec('survey', f'SV-{i + 1:04d}')
        r['batch'] = rng.choice(batches)
        r['platform'] = rng.choice(ch_in)
        u = rng.random()
        if u < 0.38:
            r['nps'] = rng.randrange(9, 11)
        elif u < 0.60:
            r['nps'] = rng.randrange(7, 9)
        else:
            r['nps'] = rng.randrange(0, 7)
        r['csat'] = rng.randrange(1, 6)
        code = rng.choices(['P01', 'P02', 'P03', 'P04', 'P05', 'P06', 'P07', 'P08'],
                           weights=[0.15, 0.13, 0.14, 0.05, 0.12, 0.08, 0.12, 0.21], k=1)[0]
        # 65% 有开放文本；问题分类标签约55%填充（问卷可选分类）
        if rng.random() < 0.65:
            r['text'] = rng.choice(SURVEY_TEXT[code])
        if rng.random() < 0.55:
            r['cat_label'] = label_of(code)
        recs.append(r)
    return recs


def gen_social():
    recs = []
    plats = ['小红书', '微博', 'Reddit', 'YouTube']
    for i in range(RAW_TARGET['social']):
        r = new_rec('social', f'SM-{i + 1:04d}')
        r['platform'] = rng.choice(plats)
        r['t'] = f"{rand_date().isoformat()} {rng.randrange(0, 24):02d}:{rng.randrange(0, 60):02d}"
        if rng.random() > 0.30:
            r['cust'] = '匿名'  # 70% 匿名，不参与去重
        code = rng.choices(['P01', 'P02', 'P03', 'P04', 'P05', 'P06', 'P07', 'P08'],
                           weights=[0.14, 0.13, 0.14, 0.05, 0.11, 0.08, 0.10, 0.25], k=1)[0]
        r['text'] = rng.choice(SOCIAL_TEXT[code]).format(sku=SKUS[r['sku']])
        r['helpful'] = rng.randrange(0, 5000)
        recs.append(r)
    return recs


def gen_store():
    recs = []
    stores = ['SH-S01', 'CD-S01', 'LA-P01', 'NY-P01', 'SEA-P01']
    fb_types = ['POS小票备注', '店长巡店记录', '会员档案备注']
    for i in range(RAW_TARGET['store']):
        r = new_rec('store', f'ST-{i + 1:04d}')
        r['store'] = rng.choice(stores)
        r['platform'] = rng.choice(fb_types)
        r['t'] = f"{rand_date().isoformat()} {rng.randrange(9, 21):02d}:{rng.randrange(0, 60):02d}"
        if rng.random() < 0.25:
            r['cust'] = '匿名-门店'
        code = rng.choices(['P01', 'P02', 'P03', 'P04', 'P05', 'P06', 'P07', 'P08'],
                           weights=[0.15, 0.16, 0.16, 0.05, 0.11, 0.07, 0.10, 0.20], k=1)[0]
        r['text'] = rng.choice(STORE_TEXT[code]).format(sku=SKUS[r['sku']])
        recs.append(r)
    return recs


# ============================================================
# 跨渠道去重判例簇（12 簇 27 条记录 → 合并 12 条，剔除 15 条）
# 簇客户号使用 K-91xx 段（避开随机池 K-1001~1399，杜绝意外合并）。
# 成员元组格式：
#   ticket: (ch, t, cat_label, text, csat, platform)
#   review: (ch, t, platform, text, star, helpful)
#   survey: (ch, t, platform, text, nps, csat, batch)
#   social: (ch, t, platform, text, helpful)
#   store:  (ch, t, store, fb_type, text)
# ============================================================
CLUSTERS = [
    dict(cid='D01', cust='K-9101', sku='BB-1000', issue='P02', members=[
        ('ticket', '2026-01-12 10:24', '尺码描述',
         '商品尺码与详情页标注不符，实际偏小一码，要求退换', 4, '天猫'),
        ('review', '2026-01-13 20:41', 'Amazon US',
         '尺码偏小，建议拍大一码，和页面标注差一截', 2, 37),
        ('social', '2026-01-14 20:11', '小红书',
         '吐槽棉朵BB-1000婴儿车尺码标注有问题，实物比图小一圈', 860),
    ]),
    dict(cid='D02', cust='K-9102', sku='NB-DB01', issue='P04', members=[
        ('ticket', '2026-02-03 14:02', '安全健康',
         '宝宝使用后臀部出现红疹，怀疑过敏，要求检测报告并赔偿', 2, '京东'),
        ('review', '2026-02-04 09:18', 'TikTok Shop US',
         '宝宝用了之后起疹子了，已停用，有没有同款宝妈', 1, 12),
        ('survey', '2026-02-06 12:30', '天猫',
         '孩子用了之后呛咳了一次，有点担心材质安全', 3, 1, '发货后7天触达'),
    ]),
    dict(cid='D03', cust='K-9103', sku='CS-200', issue='P03', members=[
        ('ticket', '2026-01-25 09:41', '质量问题',
         '安全座椅卡扣开胶脱落，无法正常使用，要求换货', 1, '天猫'),
        ('review', '2026-01-26 18:55', 'Shopify独立站',
         '用了两周就开胶了，质量堪忧，不建议买', 1, 8),
    ]),
    dict(cid='D04', cust='K-9104', sku='FM-02', issue='P06', members=[
        ('review', '2026-03-08 15:22', 'Amazon DE',
         '满减凑单规则太坑，差点被套路，价格还不如日常', 2, 21),
        ('survey', '2026-03-10 10:05', 'Shopify独立站',
         '优惠券用不了，活动价比日常还贵，体验差', 3, 2, '2026-03月度回访'),
    ]),
    dict(cid='D05', cust='K-9105', sku='BF-150', issue='P01', members=[
        ('ticket', '2026-02-18 16:33', '物流时效',
         '订单物流信息停滞5天未更新，催促尽快发货', 3, '抖音'),
        ('store', '2026-02-19 11:20', 'SH-S01', 'POS小票备注',
         '顾客反馈BF-150奶瓶快递延迟超一周，要求门店协助催件'),
    ]),
    dict(cid='D06', cust='K-9106', sku='BS-300', issue='P05', members=[
        ('ticket', '2026-03-15 11:08', '客服服务',
         '多次联系客服未得到有效解决方案，要求正式回复', 2, '小程序'),
        ('social', '2026-03-16 09:27', '微博',
         '@棉朵BloomBaby 客服是机器人吗？问题推来推去没人管', 1200),
    ]),
    dict(cid='D07', cust='K-9107', sku='MP-60', issue='P07', members=[
        ('review', '2026-01-30 14:47', 'TikTok Shop UK',
         'refund took forever, had to chase support twice', 2, 15),
        ('survey', '2026-02-02 20:15', 'TikTok Shop UK',
         '退款拖了半个月才到账，太慢了', 2, 1, '退货后回访'),
    ]),
    dict(cid='D08', cust='K-9108', sku='TK-100', issue='P02', members=[
        ('review', '2026-02-21 10:36', 'Amazon US',
         '尺寸和页面标注差很多，积木比图小一圈', 2, 44),
        ('social', '2026-02-22 18:45', 'Reddit',
         'the toy block set size is not as described, smaller than the photos show', 320),
    ]),
    dict(cid='D09', cust='K-9109', sku='SC-250', issue='P01', members=[
        ('ticket', '2026-03-05 13:19', '物流破损',
         '包裹被淋湿，吸管杯疑似受潮，要求检测处理', 2, 'Shopify独立站'),
        ('review', '2026-03-06 21:08', 'Shopify独立站',
         '包裹破损严重，外箱都压瘪了，杯子也受影响', 1, 6),
    ]),
    dict(cid='D10', cust='K-9110', sku='CM-90', issue='P03', members=[
        ('review', '2026-03-22 16:52', 'Amazon UK',
         'mattress arrived with a big stain, quality issue', 1, 19),
        ('store', '2026-03-23 10:11', 'NY-P01', '店长巡店记录',
         '顾客反馈CM-90护脊床垫表面有污渍瑕疵，要求退换'),
    ]),
    dict(cid='D11', cust='K-9111', sku='FW-80', issue='P04', members=[
        ('ticket', '2026-01-19 15:47', '安全健康',
         '宝宝使用湿巾后脸部红肿，怀疑过敏，要求检测报告', 1, '天猫'),
        ('review', '2026-01-20 09:26', 'Amazon US',
         'gives my baby a rash, stopped using immediately', 1, 52),
        ('social', '2026-01-21 12:03', '小红书',
         '棉朵FW-80湿巾用了起疹子了，有没有同款宝妈求助', 2100),
    ]),
    dict(cid='D12', cust='K-9112', sku='SW-60', issue='P08', members=[
        ('survey', '2026-03-28 19:40', '天猫',
         '咨询SW-60感统球是否适合8月龄宝宝，想再买一份', 9, 5, '2026-03月度回访'),
        ('social', '2026-03-29 10:36', 'YouTube',
         'wondering if the sensory ball is worth it for toddlers', 410),
    ]),
]


def inject_clusters():
    seq = {'ticket': 900, 'review': 900, 'survey': 900, 'social': 900, 'store': 900}
    out = []
    for cl in CLUSTERS:
        for m in cl['members']:
            ch, t = m[0], m[1]
            seq[ch] += 1
            r = new_rec(ch, f'{ch[:2].upper()}C{cl["cid"][1:]}-{seq[ch]:04d}', cust=cl['cust'])
            r['cluster'] = cl['cid']
            r['btag'] = 'dup_cluster'
            r['t'] = t
            r['sku'] = cl['sku']
            if ch == 'ticket':
                _, _, label, text, csat, plat = m
                r['cat_label'], r['text'], r['csat'], r['platform'] = label, text, csat, plat
            elif ch == 'review':
                _, _, plat, text, star, helpful = m
                r['platform'], r['text'], r['star'], r['helpful'] = plat, text, star, helpful
                r['t'] = f'{t} 00:00'
            elif ch == 'survey':
                _, _, plat, text, nps, csat, batch = m
                r['platform'], r['text'], r['nps'], r['csat'], r['batch'] = plat, text, nps, csat, batch
            elif ch == 'social':
                _, _, plat, text, helpful = m
                r['platform'], r['text'], r['helpful'] = plat, text, helpful
            elif ch == 'store':
                _, _, store, fb, text = m
                r['store'], r['platform'], r['text'] = store, fb, text
            out.append(r)
    return out


# ============================================================
# 边界判例注入
# ============================================================
def inject_boundary():
    extra = []
    n = [0]

    def add(ch, **kw):
        n[0] += 1
        r = new_rec(ch, f'BD-{n[0]:04d}')
        for k, v in kw.items():
            r[k] = v
        extra.append(r)
        return r

    # ---- 时间窗外（8 条） ----
    add('review', platform='Amazon US', sku='NB-DB01',
        t='2025-12-28 10:15', text='去年买的纸尿裤还行，就是物流慢', star=3,
        btag='win_out', helpful=4)
    add('review', platform='TikTok Shop US', sku='BF-150',
        t='2026-04-02 09:40', text='刚收到奶瓶，质量还不错', star=4,
        btag='win_out', helpful=2)
    add('ticket', platform='天猫', sku='MP-60',
        t='2025-12-30 18:22', cat_label='退换售后',
        text='隔尿垫退货运费争议，要求平台介入', csat=2, btag='win_out')
    add('survey', platform='京东', sku='FW-80',
        t='2026-04-01 08:05', nps=9, csat=5, text='', batch='2026-03月度回访',
        btag='win_out')
    add('social', platform='小红书', sku='TK-100',
        t='2025-12-20 21:14', text='求问棉朵积木还在卖吗', helpful=33,
        cust='匿名', btag='win_out')
    add('store', platform='店长巡店记录', store='CD-S01',
        t='2025-12-29 16:40', text='顾客反馈隔尿垫尺码偏小要求退换',
        cust='匿名-门店', btag='win_out')
    add('review', platform='Shopify独立站', sku='BS-300',
        t='2026-04-03 12:30', text='洗护用品用完会回购', star=5,
        btag='win_out', helpful=1)
    add('ticket', platform='抖音', sku='SC-250',
        t='2026-04-02 15:11', cat_label='物流时效',
        text='吸管杯订单物流延迟，要求尽快发货', csat=3, btag='win_out')

    # ---- 垃圾/广告（14 条） ----
    spam_texts = [
        ('加微信 xxx888 详聊，内部渠道拿货', 'review', 'Amazon US'),
        ('click here bit.ly/xxx for free samples', 'review', 'Shopify独立站'),
        ('免费领取婴儿车抽奖，私信我', 'social', '微博'),
        ('😊😊😊', 'social', '小红书'),
        ('asdfghjkl qwerty', 'review', 'TikTok Shop UK'),
        ('独立站大促折扣码 XXX 立减50，速来', 'social', 'Reddit'),
        ('加我vx：baby2026，代理加盟', 'store', None),
        ('免费领取纸尿裤试用装，点击报名', 'ticket', '小程序'),
        ('关注我主页有惊喜，互粉互赞', 'social', 'YouTube'),
        ('优惠券群链接 t.cn/xxx 进群领券', 'review', 'Amazon DE'),
        ('代购渠道，价格比官方便宜一半', 'social', '微博'),
        ('兼职刷单日结300，联系我', 'review', 'TikTok Shop US'),
        ('直播间抽奖链接 pan.xxx 复制打开', 'social', '小红书'),
        ('whatsapp me for discount code', 'survey', '独立站'),
    ]
    for txt, ch, plat in spam_texts:
        kw = dict(text=txt, btag='spam', t=rand_dt())
        if plat:
            kw['platform'] = plat
        if ch == 'store':
            kw['store'] = 'LA-P01'
            kw['platform'] = 'POS小票备注'
        elif ch == 'ticket':
            kw['cat_label'] = ''
            kw['csat'] = None
        elif ch == 'survey':
            kw['nps'] = None
            kw['csat'] = None
            kw['batch'] = ''
        else:
            kw['star'] = rng.choice([1, 3, 5])
        if ch == 'social':
            kw['cust'] = '匿名'
        add(ch, **kw)

    # ---- 渠道内完全重复（8 对：保留首条，剔除后续 8 条） ----
    dup_src = [
        ('review', dict(platform='Amazon US', sku='NB-DB02',
                        t='2026-01-15 10:30', text='夜用纸尿裤吸收一般，容易侧漏', star=2,
                        helpful=9)),
        ('ticket', dict(platform='京东', sku='CM-50',
                        t='2026-02-10 09:15', cat_label='质量问题',
                        text='护臀膏管口开裂，膏体漏出，要求退换', csat=2)),
        ('survey', dict(platform='小程序', sku='SC-250',
                        t='2026-02-14 20:00', nps=5, csat=2,
                        text='吸管杯漏水，喝水全洒了', batch='2026-02月度回访')),
        ('social', dict(platform='微博', sku='BS-4P',
                        t='2026-03-02 11:20', text='棉朵床品四件套起球严重，质量不行',
                        helpful=450, cust='匿名')),
        ('review', dict(platform='TikTok Shop UK', sku='SW-60',
                        t='2026-03-11 15:45', text='感统球味道有点大，通风后好多了',
                        star=3, helpful=3)),
        ('ticket', dict(platform='天猫', sku='FM-02',
                        t='2026-03-18 14:30', cat_label='价格促销',
                        text='辅食机满减规则与页面宣传不符，要求退差价', csat=3)),
        ('store', dict(platform='店长巡店记录', store='SEA-P01',
                        t='2026-01-28 10:05', text='顾客反馈床品套色差大与样品不符',
                        cust='匿名-门店')),
        ('review', dict(platform='Shopify独立站', sku='CS-200',
                        t='2026-02-25 18:20', text='安全座椅说明书缺页，联系客服补发',
                        star=4, helpful=2)),
    ]
    for ch, base in dup_src:
        add(ch, **dict(base))
        add(ch, **dict(base))  # 完全重复第二条

    # ---- 系统/测试记录（4 条） ----
    sys_cases = [
        ('ticket', dict(platform='系统', cat_label='', text='【系统通知】工单已自动分配至售后组',
                        csat=None, btag='system')),
        ('review', dict(platform='Amazon US', sku='FW-80',
                        t='2026-02-08 03:12', text='TEST REVIEW DO NOT PUBLISH',
                        star=5, btag='system', helpful=0)),
        ('survey', dict(platform='系统回收', sku='',
                        t='2026-03-01 00:00', nps=None, csat=None, text='',
                        batch='接口联调测试', btag='system')),
        ('store', dict(platform='POS小票备注', store='SH-S01',
                        t='2026-03-20 12:00', text='【测试】门店反馈功能联调记录',
                        cust='匿名-门店', btag='system')),
    ]
    for ch, kw in sys_cases:
        add(ch, **kw)

    # ---- 空文本/无有效信号（5 条） ----
    empty_cases = [
        ('review', dict(platform='Amazon DE', sku='MP-60',
                        t='2026-01-22 14:00', text='', star=None, helpful=0)),
        ('survey', dict(platform='天猫', sku='TK-100',
                        t='2026-02-17 10:30', nps=None, csat=None, text='',
                        batch='2026-02月度回访')),
        ('social', dict(platform='YouTube', sku='CM-90',
                        t='2026-03-08 19:00', text='', helpful=0, cust='匿名')),
        ('ticket', dict(platform='小程序', sku='BF-150',
                        t='2026-03-25 16:45', cat_label='', text='', csat=None)),
        ('store', dict(platform='会员档案备注', store='NY-P01',
                        t='2026-01-31 11:15', text='', cust='匿名-门店')),
    ]
    for ch, kw in empty_cases:
        add(ch, **kw)

    # ---- 编码缺失判例：标签缺失但文本可编码（5 条） ----
    miss_cases = [
        ('review', dict(platform='Amazon UK', sku='NB-DB01',
                        t='2026-01-26 09:30', text='物流信息乱跳，显示签收但没收到货',
                        star=1, helpful=11)),
        ('review', dict(platform='TikTok Shop US', sku='CM-50',
                        t='2026-02-12 20:15', text='护臀膏管口开裂，膏体漏了一地',
                        star=1, helpful=5)),
        ('social', dict(platform='小红书', sku='BF-150',
                        t='2026-03-07 22:40', text='棉朵奶瓶快递丢件了，等了半个月',
                        helpful=180, cust='K-2451')),
        ('store', dict(platform='POS小票备注', store='CD-S01',
                        t='2026-02-27 15:20', text='顾客反馈婴儿车轮子卡住推不动',
                        cust='K-2462')),
        ('survey', dict(platform='抖音', sku='BS-300',
                        t='2026-03-15 12:00', nps=4, csat=2,
                        text='洗发水有异味，宝宝用着直皱眉', batch='2026-03月度回访')),
    ]
    for ch, kw in miss_cases:
        add(ch, **kw)

    # ---- 编码缺失判例：文本不可编码 → P99 待复核（3 条） ----
    p99_cases = [
        ('social', dict(platform='微博', sku='SW-60',
                        t='2026-02-05 13:30', text='棉朵最近上新了吗，蹲一个',
                        helpful=95, cust='匿名')),
        ('review', dict(platform='Amazon US', sku='TK-100',
                        t='2026-03-19 11:00', text='ok', star=3, helpful=0)),
        ('survey', dict(platform='独立站', sku='SC-250',
                        t='2026-01-18 09:45', nps=8, csat=4, text='',
                        batch='发货后7天触达')),
    ]
    for ch, kw in p99_cases:
        add(ch, **kw)

    # ---- 情感混合判例（显式 MIX，4 条） ----
    mix_cases = [
        ('review', dict(platform='Amazon US', sku='BB-1000',
                        t='2026-02-14 16:20', text='产品质量不错但物流太慢，等得着急',
                        star=3, helpful=26)),
        ('review', dict(platform='Shopify独立站', sku='BF-150',
                        t='2026-03-10 10:05', text='奶瓶质量很好很喜欢，但客服回复太慢了',
                        star=4, helpful=8)),
        ('social', dict(platform='小红书', sku='NB-DB01',
                        t='2026-02-24 21:33', text='棉朵纸尿裤吸收很好会回购，就是物流慢了点',
                        helpful=340, cust='K-2477')),
        ('survey', dict(platform='天猫', sku='FM-02',
                        t='2026-03-26 17:50', nps=8, csat=4,
                        text='辅食机好用推荐给朋友，但发票开具太慢', batch='2026-03月度回访')),
    ]
    for ch, kw in mix_cases:
        add(ch, **kw)

    # ---- 混合情感补充（工单/门店 2 条） ----
    add('ticket', platform='京东', sku='CS-200',
        t='2026-02-19 13:40', cat_label='客服服务',
        text='客服态度不错回复也快，但安全座椅说明书缺页一直没人管', csat=3,
        btag='mixed')
    add('store', platform='店长巡店记录', store='LA-P01',
        t='2026-03-12 11:30', text='顾客反馈床品套质量不错会回购，但退货运费争议未解决',
        cust='K-2488', btag='mixed')

    return extra


# ============================================================
# 漏斗：去重 → 标准化 → 质量校验
# ============================================================
def dedup_cross_channel(recs):
    """R-02：非匿名客户 + 同SKU + 同问题编码(预判) + 反馈时间差≤7天 + 不同渠道
    且双方均在归集窗口内 → 同人同事件合并。"""
    n = len(recs)
    parent = list(range(n))

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    keys = []
    for r in recs:
        keys.append((r['cust'], r['sku'], resolve_issue(r), d(r['t'])))
    anon = {'匿名', '匿名-门店', ''}
    for i in range(n):
        if keys[i][0] in anon or not in_window(keys[i][3]):
            continue
        for j in range(i + 1, n):
            if keys[j][0] in anon or not in_window(keys[j][3]):
                continue
            if recs[i]['ch'] == recs[j]['ch']:
                continue
            if keys[i][0] != keys[j][0] or keys[i][1] != keys[j][1] or keys[i][2] != keys[j][2]:
                continue
            if abs((keys[i][3] - keys[j][3]).days) > 7:
                continue
            union(i, j)
    groups = {}
    for i in range(n):
        groups.setdefault(find(i), []).append(i)
    return [g for g in groups.values() if len(g) > 1]


def canon_index(g, recs):
    return min(g, key=lambda i: (CH_PRIO[recs[i]['ch']], d(recs[i]['t']), recs[i]['rid']))


def run_funnel(recs):
    """执行漏斗，返回 (ledger, removed, merged_groups)。"""
    merged_groups = dedup_cross_channel(recs)
    merged_idx = {canon_index(g, recs): sorted(g, key=lambda i: (CH_PRIO[recs[i]['ch']], recs[i]['rid']))
                  for g in merged_groups}
    noncanon = set()
    for g in merged_groups:
        noncanon.update(g)
    noncanon -= set(merged_idx.keys())
    dedup_removed = len(noncanon)

    # ---- S2 标准化：统一字段编码 ----
    std, std_pos = [], {}
    for i, r in enumerate(recs):
        if i in noncanon:
            continue
        rr = dict(r)
        rr['issue_code'] = resolve_issue(r)
        rr['sent'] = sentiment_of(r)
        std_pos[i] = len(std)
        std.append(rr)
    for canon_i, members in merged_idx.items():
        k = std_pos[canon_i]
        std[k]['merged_members'] = [recs[i] for i in members]
        std[k]['src_count'] = len(members)
        std[k]['merged_channels'] = [CH_NAME[recs[i]['ch']] for i in members]
    for x in std:
        x.setdefault('src_count', 1)
        x.setdefault('merged_channels', [CH_NAME[x['ch']]])

    # ---- S3 质量校验（R-06，先命中先剔除） ----
    ledger, removed = [], []
    seen_norm = {}
    for r in std:
        reason = None
        dt = d(r['t'])
        if not in_window(dt):
            reason = '窗口外'
        else:
            key = (r['ch'], re.sub(r'\s+', '', (r['text'] or '').lower()), r['t'])
            if key in seen_norm:
                reason = '渠道内重复'
            else:
                seen_norm[key] = r['rid']
        if reason is None:
            if r.get('btag') == 'system' or '测试' in (r['text'] or '') or \
               re.search(r'\btest\b', (r['text'] or ''), re.I):
                reason = '系统/测试'
            elif is_spam(r):
                reason = '垃圾/广告'
            elif not (r['text'] or '').strip() and r['star'] is None \
                    and r['nps'] is None and r['csat'] is None:
                reason = '空文本无效'
        (removed if reason else ledger).append((r, reason) if reason else r)

    # ---- S4 排序 + 归集ID ----
    ledger.sort(key=lambda r: (r['t'], CH_PRIO[r['ch']], r['rid']))
    for i, r in enumerate(ledger, 1):
        r['agg_id'] = f'VOC-2026Q1-{i:04d}'
    return ledger, removed, merged_groups


SPAM_PAT = re.compile(
    r'(加微信|加我vx|vx[:：]|bit\.ly|t\.cn/|whatsapp|兼职|刷单|代购|互粉|互赞|'
    r'关注我|主页有惊喜|抽奖链接|pan\.|test test|asdfgh|qwerty|免费领取|'
    r'代理加盟|进群领券|折扣码|DO NOT PUBLISH|复制打开)', re.I)
EMOJI_PAT = re.compile('[\U0001F300-\U0001FAFF\u2600-\u27BF\uFE0F\u200d]')
PUNCT_OR_SYM = re.compile(r'[^\w\u4e00-\u9fff]')


def is_spam(r):
    txt = r['text'] or ''
    if SPAM_PAT.search(txt):
        return True
    if not txt.strip():
        return False
    # 纯符号/表情/乱码：剔除 emoji、空白与中英文标点后不足4字符，
    # 且原文含 emoji 或符号（短中文如「还行吧」不误判）
    core = EMOJI_PAT.sub('', txt)
    core = PUNCT_OR_SYM.sub('', core)
    if len(core) < 4 and (EMOJI_PAT.search(txt) or PUNCT_OR_SYM.search(txt)):
        return True
    return False


# ============================================================
# xlsx 写出辅助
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


def fmt_dt(t):
    return t if ' ' in t else f'{t} 00:00'


def issue_name(code):
    return ISSUE.get(code, code)


def agg_summary_text(r):
    base = (r['text'] or '')[:60]
    if r['src_count'] > 1:
        base += f'（合并{r["src_count"]}渠道：{"、".join(r["merged_channels"])}）'
    return base


ALL_RECS = []
CH_NAMES = [CH_NAME[k] for k in CH_ORDER]


# ============================================================
# 附件生成
# ============================================================
def gen_attachments():
    # ---------- 附件01 客服工单 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows = []
    tks = [x for x in ALL_RECS if x['ch'] == 'ticket']
    for i, r in enumerate(tks, 1):
        rows.append([f'GD-{i:04d}', r['t'], r['platform'], r['cust'],
                     f'SO-{81000 + i}', r['sku'], r['cat_label'] or '（未标注）',
                     r['text'], '已办结' if i % 3 else '处理中',
                     r['csat'] if r['csat'] is not None else ''])
    write_table(wb, '工单原始明细', f'客服工单VOC原始数据（{WINDOW_TXT}归集窗口，含判例簇与边界记录）',
                ['工单号', '受理时间', '受理渠道', '客户ID', '关联订单号', '商品SKU',
                 '问题分类标签', '问题摘要', '工单状态', 'CSAT评分'],
                rows, [12, 18, 14, 10, 12, 10, 12, 60, 10, 10])
    write_table(wb, '口径说明', '客服工单数据口径',
                ['字段', '口径'], [
                    ['受理渠道', '客户发起投诉的渠道：天猫/京东/抖音/小程序/门店/黑猫投诉/Amazon US/Shopify独立站/TikTok Shop US'],
                    ['问题分类标签', '客服受理时填写的原始分类，允许为空（编码缺失判例）；为空时按附件05关键词规则编码'],
                    ['CSAT评分', '工单关闭后客户满意度1-5分，允许为空'],
                    ['客户ID', '脱敏客户标识K-xxxx；匿名工单标记「匿名」'],
                    ['时间口径', '受理时间为准；归集窗口2026-01-01~2026-03-31含首尾'],
                ], [18, 100])
    wb.save(os.path.join(ATT, '附件01_客服工单VOC原始数据.xlsx'))

    # ---------- 附件02 商品评论 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows = []
    for i, r in enumerate([x for x in ALL_RECS if x['ch'] == 'review'], 1):
        rows.append([f'PL-{i:04d}', r['platform'], r['sku'], SKUS[r['sku']],
                     fmt_dt(r['t']), r['star'] if r['star'] is not None else '（缺失）',
                     '是' if i % 10 else '否', r['text'],
                     r['helpful'] if r['helpful'] is not None else '',
                     r['cat_label'] or '（未标注）'])
    write_table(wb, '评论原始明细', f'商品评论VOC原始数据（{WINDOW_TXT}，Amazon/TikTok/独立站六平台）',
                ['评论ID', '平台', '商品SKU', '商品品名', '评论时间', '星级',
                 'Verified购买', '评论文本', '有用数', '平台问题标签'],
                rows, [10, 16, 10, 12, 18, 8, 12, 60, 8, 12])
    write_table(wb, '口径说明', '商品评论数据口径',
                ['字段', '口径'], [
                    ['平台', 'Amazon US/Amazon DE/Amazon UK/TikTok Shop US/TikTok Shop UK/Shopify独立站'],
                    ['星级', '1-5星，允许缺失（编码缺失判例）；缺失时情感编码走文本词表与渠道兜底'],
                    ['平台问题标签', '平台侧原始问题分类标签，允许为空'],
                    ['有用数', '平台标记的有用票数，仅作参考不参与编码'],
                    ['时间口径', '评论发表时间为准；超出归集窗口的记录在质量校验阶段剔除'],
                ], [16, 100])
    wb.save(os.path.join(ATT, '附件02_商品评论VOC原始数据.xlsx'))

    # ---------- 附件03 NPS/CSAT 调研 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows = []
    for i, r in enumerate([x for x in ALL_RECS if x['ch'] == 'survey'], 1):
        rows.append([f'SV-{i:04d}', r['batch'] or '（未注明批次）', r['platform'], r['cust'],
                     fmt_dt(r['t']), r['nps'] if r['nps'] is not None else '（缺失）',
                     r['csat'] if r['csat'] is not None else '（缺失）',
                     r['cat_label'] or '（未标注）', r['text'] or '（无开放文本）'])
    write_table(wb, '调研回收明细', f'NPS/CSAT调研回收原始数据（{WINDOW_TXT}）',
                ['回收ID', '调研批次', '回收渠道', '客户ID', '反馈时间', 'NPS推荐分',
                 'CSAT满意度', '问题分类', '开放文本'],
                rows, [10, 18, 12, 10, 18, 12, 12, 12, 56])
    write_table(wb, '口径说明', 'NPS/CSAT调研数据口径',
                ['字段', '口径'], [
                    ['NPS推荐分', '0-10分，9-10推荐者/7-8中立者/0-6贬损者；允许缺失'],
                    ['CSAT满意度', '1-5分；允许缺失'],
                    ['问题分类', '调研问卷可选分类，允许为空；为空时按开放文本关键词编码，仍无法编码→P99待复核'],
                    ['开放文本', '允许为空；空文本且无结构化信号的记录在质量校验阶段剔除'],
                    ['调研批次', '月度回访/触达回访/事件回访批次标识'],
                ], [18, 100])
    wb.save(os.path.join(ATT, '附件03_NPS调研回收原始数据.xlsx'))

    # ---------- 附件04 社媒论坛 + 门店POS ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows = []
    for i, r in enumerate([x for x in ALL_RECS if x['ch'] == 'social'], 1):
        rows.append([f'SM-{i:04d}', r['platform'], fmt_dt(r['t']), r['cust'],
                     '是' if ('棉朵' in r['text'] or 'BloomBaby' in r['text']) else '否',
                     r['text'], r['helpful'] if r['helpful'] is not None else ''])
    write_table(wb, '社媒论坛声量明细', f'社媒/论坛公开声量数据（{WINDOW_TXT}）',
                ['帖子ID', '平台', '发布时间', '作者标识', '是否@品牌', '文本内容', '互动量'],
                rows, [10, 10, 18, 10, 10, 70, 10])
    rows = []
    for i, r in enumerate([x for x in ALL_RECS if x['ch'] == 'store'], 1):
        rows.append([f'ST-{i:04d}', r['store'], fmt_dt(r['t']), r['platform'], r['cust'],
                     r['sku'], r['text']])
    write_table(wb, '门店POS与店长反馈明细', '线下门店POS小票备注/店长巡店/会员档案反馈',
                ['反馈ID', '门店编码', '反馈时间', '反馈类型', '客户ID', '商品SKU', '问题描述'],
                rows, [10, 10, 18, 16, 12, 10, 60])
    write_table(wb, '口径说明', '社媒与门店数据口径',
                ['字段', '口径'], [
                    ['社媒平台', '小红书/微博/Reddit/YouTube公开发帖与评论'],
                    ['作者标识', '匿名用户标记「匿名」，不参与跨渠道去重；可识别客户标记K-xxxx'],
                    ['互动量', '点赞+评论+转发合计，仅作声量参考不参与编码'],
                    ['门店编码', 'SH-S01上海静安旗舰店/CD-S01成都春熙旗舰店/LA-P01/NY-P01/SEA-P01北美合作门店'],
                    ['反馈类型', 'POS小票备注/店长巡店记录/会员档案备注；匿名门店反馈标记「匿名-门店」'],
                    ['时间口径', '发帖/反馈发生时间为准；超出归集窗口在质量校验阶段剔除'],
                ], [18, 100])
    wb.save(os.path.join(ATT, '附件04_社媒论坛与门店POS反馈.xlsx'))

    # ---------- 附件05 归集清洗规则与字段字典 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['R-01', '归集时间窗', f'归集窗口={WINDOW_TXT}（含首尾）；以各记录「反馈发生时间」为准，窗外记录在质量校验阶段剔除，剔除原因=窗口外。', '一条事实一个时间口径'],
        ['R-02', '跨渠道去重', '非匿名客户标识 + 同一商品SKU + 同一问题分类编码（标准化预判） + 反馈时间差≤7天 + 不同渠道且双方均在窗口内 → 判定同人同事件，合并为一条归集记录；主渠道按 客服工单>商品评论>NPS/CSAT>社媒/论坛>门店POS 优先，同优先级取最早时间；合并记录保留全部渠道列表与来源记录数。', '匿名记录不参与去重'],
        ['R-03', '字段映射', '各渠道原始字段统一映射为：归集ID/主渠道/合并渠道/反馈时间/客户标识/商品SKU/问题分类编码/情感编码/星级/NPS/CSAT/原文摘要/质量标记/来源记录数。', '映射字典见「字段映射字典」表'],
        ['R-04', '情感编码', '①文本同时命中正面词表≥1且负面/问题词表≥1 → MIX；②否则命中负面词表 → NEG；③否则命中正面词表 → POS；④词表全未命中时按结构化信号：评论星级≤2→NEG/=3→NEU/≥4→POS，NPS≤6→NEG/7-8→NEU/9-10→POS，CSAT≤2→NEG/3→NEU/≥4→POS；⑤仍无信号：工单/门店→NEG，其余→NEU。正面词前一字为不/没/无/未时不计命中。', '混合情感以负面问题维度参与分类编码'],
        ['R-05', '问题分类编码', '渠道原始分类标签→编码映射优先；标签缺失/无法映射时按文本关键词表编码（P04→P03→P01→P02→P07→P06→P05→P08顺序先命中先得）；仍无法编码→P99未分类待复核。P99单独列示，不并入P08。', '编码表见「问题分类编码表」'],
        ['R-06', '质量校验', '按序判定，先命中先剔除：a)时间窗外；b)渠道内完全重复（同渠道+同规范化文本+同一反馈时间戳，保留首条）；c)系统/测试记录；d)垃圾/广告（引流、刷单、乱码、纯表情、测试文本）；e)空文本且无星级/NPS/CSAT任一结构化信号。', '每条剔除记录保留唯一剔除原因'],
        ['R-07', 'NPS/CSAT口径', 'NPS推荐分9-10=推荐者、7-8=中立者、0-6=贬损者；CSAT 1-5原样保留；两字段允许缺失，缺失不影响归集但影响分层统计分母。', '分层统计仅统计主渠道=NPS/CSAT调研的归集记录'],
        ['R-08', '归集台账', '有效记录按反馈时间升序编归集ID；合并记录的分类编码/情感编码取主渠道记录，时间取成员最早时间，客户标识/SKU各成员一致。', '台账为唯一归集结果家'],
    ]
    write_table(wb, '清洗规则总表', 'VOC归集清洗规则R-01~R-08',
                ['规则编号', '规则名称', '规则正文', '执行说明'], rules, [10, 18, 110, 24])
    write_table(wb, '问题分类编码表', '问题分类编码表（R-05）',
                ['编码', '分类名称', '典型关键词（中文/英文）', '判定说明'], [
                    ['P01', '物流时效与破损', '物流/快递/延迟/破损/丢件/签收/shipping/delivery/tracking', '时效、丢件、包装破损、派送问题'],
                    ['P02', '描述不符与尺码', '尺码/偏小/偏大/描述/不符/颜色/页面/标注/size/color', '详情页与实物差异、尺码颜色争议'],
                    ['P03', '商品质量缺陷', '划痕/开胶/异味/掉漆/失灵/损坏/做工/瑕疵/defect/broken', '功能失效、做工瑕疵、异味变形'],
                    ['P04', '安全健康', '过敏/起疹/红疹/呛咳/异物/召回/检测报告/rash/recall/safety', '婴幼儿安全健康敏感类，优先级最高'],
                    ['P05', '客服服务', '客服/态度/回复/推诿/售后/响应/customer service/rude', '响应时效、态度、售后推诿'],
                    ['P06', '价格与促销', '价格/优惠券/满减/促销/折扣/差价/price/coupon', '价差、优惠规则、促销争议'],
                    ['P07', '退换售后', '退货/退款/换货/运费/到账/refund/return/exchange', '退换流程、退款时效、运费承担'],
                    ['P08', '咨询与其他', '咨询/询问/是否适合/月龄/发票/积分/会员/推荐/回购/question/recommend', '使用咨询、规则咨询、一般性反馈'],
                    ['P99', '未分类待复核', '关键词与标签均无法命中', '人工复核队列，不并入P08'],
                ], [10, 18, 70, 40])
    write_table(wb, '字段映射字典', '渠道字段→归集字段映射（R-03）',
                ['归集字段', '客服工单', '商品评论', 'NPS/CSAT调研', '社媒/论坛', '门店POS/店长'], [
                    ['反馈时间', '受理时间', '评论时间', '反馈时间', '发布时间', '反馈时间'],
                    ['客户标识', '客户ID', '（无，按匿名处理）', '客户ID', '作者标识', '客户ID（可空）'],
                    ['商品SKU', '商品SKU', '商品SKU', '（可空）', '（从文本识别）', '商品SKU'],
                    ['问题分类标签', '问题分类标签', '平台问题标签', '问题分类', '（无）', '（从描述识别）'],
                    ['原文文本', '问题摘要', '评论文本', '开放文本', '文本内容', '问题描述'],
                    ['结构化信号', 'CSAT评分', '星级', 'NPS+CSAT', '互动量（不参与编码）', '（无）'],
                ], [16, 18, 16, 18, 16, 20])
    write_table(wb, '窗口与范围', '归集范围与边界声明',
                ['项目', '口径'], [
                    ['归集窗口', WINDOW_TXT],
                    ['数据源', '客服工单/商品评论/NPS·CSAT调研/社媒论坛/门店POS·店长反馈 五渠道'],
                    ['品牌范围', '仅棉朵BloomBaby品牌商品与官方渠道反馈'],
                    ['去重范围', '仅跨渠道同人同事件合并；渠道内重复在质量校验剔除'],
                    ['隐私口径', '客户标识均为脱敏ID；社媒匿名帖不参与去重'],
                    ['复核队列', 'P99未分类待复核记录单独导出人工复核，不进入分类分布已分类分母'],
                ], [18, 100])
    wb.save(os.path.join(ATT, '附件05_归集清洗规则与字段字典.xlsx'))


# ============================================================
# 交付物：《2026Q1 VOC反馈归集清洗台账》（5 sheet）
# ============================================================
def gen_deliverable(ledger, removed, merged_groups):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # ---- Sheet1 归集漏斗总览 ----
    raw_by = {k: 0 for k in CH_NAMES}
    for r in ALL_RECS:
        raw_by[CH_NAME[r['ch']]] += 1
    dedup_by = {k: 0 for k in CH_NAMES}
    for g in merged_groups:
        canon = canon_index(g, ALL_RECS)
        for i in g:
            if i != canon:
                dedup_by[CH_NAME[ALL_RECS[i]['ch']]] += 1
    led_by = {k: 0 for k in CH_NAMES}
    for r in ledger:
        led_by[CH_NAME[r['ch']]] += 1
    reasons = ['窗口外', '渠道内重复', '系统/测试', '垃圾/广告', '空文本无效']
    rem_by = {k: {reason: 0 for reason in reasons} for k in CH_NAMES}
    for r, reason in removed:
        rem_by[CH_NAME[r['ch']]][reason] += 1
    rem_total_by = {k: sum(rem_by[k].values()) for k in CH_NAMES}
    std_by = {k: raw_by[k] - dedup_by[k] for k in CH_NAMES}

    ws = wb.create_sheet('归集漏斗总览')
    write_title(ws, '2026Q1 VOC反馈归集清洗漏斗总览（原始记录→去重→标准化→质量校验→归集台账）', 7)
    ws.append(['漏斗阶段', '客服工单', '商品评论', 'NPS/CSAT调研', '社媒/论坛', '门店POS/店长反馈', '合计'])
    style_header(ws, 2, 7)
    funnel_rows = [
        ['S0 原始记录', *[raw_by[k] for k in CH_NAMES], '=SUM(B3:G3)'],
        ['S1 去重剔除（跨渠道同人同事件）', *[-dedup_by[k] for k in CH_NAMES], '=SUM(B4:G4)'],
        ['S2 标准化后记录', *[std_by[k] for k in CH_NAMES], '=SUM(B5:G5)'],
        ['S3 质量校验剔除', *[-rem_total_by[k] for k in CH_NAMES], '=SUM(B6:G6)'],
        ['S4 归集台账有效记录', *[led_by[k] for k in CH_NAMES], '=SUM(B7:G7)'],
    ]
    for row in funnel_rows:
        ws.append(row)
    ws.append([])
    ws.append(['质量校验剔除原因明细', '', '', '', '', '', ''])
    for c in range(1, 8):
        ws.cell(row=ws.max_row, column=c).font = Font(bold=True)
    ws.append(['剔除原因', '客服工单', '商品评论', 'NPS/CSAT调研', '社媒/论坛', '门店POS/店长反馈', '合计'])
    style_header(ws, ws.max_row, 7)
    for reason in reasons:
        row = ws.max_row + 1
        ws.append([reason, *[rem_by[k][reason] for k in CH_NAMES], f'=SUM(B{row}:G{row})'])
    row = ws.max_row + 1
    ws.append(['剔除合计', *[rem_total_by[k] for k in CH_NAMES], f'=SUM(B{row}:G{row})'])
    autowidth(ws, [26, 12, 12, 14, 12, 16, 10])
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'

    # ---- Sheet2 归集台账明细 ----
    rows = []
    for r in ledger:
        rows.append([r['agg_id'], CH_NAME[r['ch']], r['src_count'],
                     '；'.join(r['merged_channels']), r['t'][:10], r['cust'],
                     r['sku'], r['issue_code'], issue_name(r['issue_code']),
                     r['sent'], r['star'] if r['star'] is not None else '',
                     r['nps'] if r['nps'] is not None else '',
                     r['csat'] if r['csat'] is not None else '',
                     agg_summary_text(r),
                     'P99待复核' if r['issue_code'] == 'P99' else '',
                     r['src_count']])
    write_table(wb, '归集台账明细', f'2026Q1 VOC反馈归集台账（{len(ledger)}条有效记录，含跨渠道合并）',
                ['归集ID', '主渠道', '合并渠道数', '合并渠道列表', '反馈日期', '客户标识',
                 '商品SKU', '问题分类编码', '问题分类名称', '情感编码', '星级', 'NPS分',
                 'CSAT分', '原文摘要', '数据质量标记', '来源记录数'],
                rows, [14, 14, 10, 30, 12, 12, 10, 12, 16, 8, 7, 8, 8, 70, 12, 10])

    # ---- Sheet3 分类分布统计（真实公式） ----
    ws = wb.create_sheet('分类分布统计')
    write_title(ws, '归集分类分布统计（COUNTIFS 公式，分母=归集台账有效记录）', 8)
    LED = "'归集台账明细'"
    ws.append(['问题分类×渠道分布', '', '', '', '', '', '', ''])
    hdr = ['问题分类编码', '分类名称', '客服工单', '商品评论', 'NPS/CSAT调研', '社媒/论坛', '门店POS/店长反馈', '合计']
    ws.append(hdr)
    style_header(ws, 3, 8)
    first = 4
    for i, code in enumerate(ISSUE_ORDER):
        row = first + i
        ws.cell(row=row, column=1, value=code)
        ws.cell(row=row, column=2, value=issue_name(code))
        for j, chn in enumerate(CH_NAMES):
            ws.cell(row=row, column=3 + j,
                    value=f'=COUNTIFS({LED}!$B$2:$B$2000,"{chn}",{LED}!$H$2:$H$2000,$A{row})')
        ws.cell(row=row, column=8, value=f'=SUM(C{row}:G{row})')
    trow = first + len(ISSUE_ORDER)
    ws.cell(row=trow, column=1, value='合计')
    for col in 'CDEFGH':
        ws.cell(row=trow, column=ord(col) - 64,
                value=f'=SUM({col}{first}:{col}{trow - 1})')
    ws.cell(row=trow + 2, column=1,
            value='注：P99未分类待复核单独列示，不并入P08；分母=归集台账全部有效记录。').font = Font(italic=True)

    er = trow + 4
    ws.cell(row=er, column=1, value='情感编码×渠道分布').font = Font(bold=True)
    ws.cell(row=er + 1, column=1, value='情感编码')
    ws.cell(row=er + 1, column=2, value='含义')
    for j, chn in enumerate(CH_NAMES):
        ws.cell(row=er + 1, column=3 + j, value=chn)
    ws.cell(row=er + 1, column=8, value='合计')
    style_header(ws, er + 1, 8)
    for i, sent in enumerate(['NEG', 'MIX', 'POS', 'NEU']):
        row = er + 2 + i
        ws.cell(row=row, column=1, value=sent)
        ws.cell(row=row, column=2, value={'NEG': '负面', 'MIX': '混合', 'POS': '正面', 'NEU': '中性'}[sent])
        for j, chn in enumerate(CH_NAMES):
            ws.cell(row=row, column=3 + j,
                    value=f'=COUNTIFS({LED}!$B$2:$B$2000,"{chn}",{LED}!$J$2:$J$2000,$A{row})')
        ws.cell(row=row, column=8, value=f'=SUM(C{row}:G{row})')
    srow = er + 6
    ws.cell(row=srow, column=1, value='合计')
    for col in 'CDEFGH':
        ws.cell(row=srow, column=ord(col) - 64,
                value=f'=SUM({col}{er + 2}:{col}{srow - 1})')

    nr = srow + 2
    ws.cell(row=nr, column=1, value='NPS分层分布（主渠道=NPS/CSAT调研的归集记录）').font = Font(bold=True)
    ws.cell(row=nr + 1, column=1, value='分层')
    ws.cell(row=nr + 1, column=2, value='记录数')
    ws.cell(row=nr + 1, column=3, value='口径')
    style_header(ws, nr + 1, 3)
    nps_defs = [
        ('推荐者', f'=COUNTIFS({LED}!$B$2:$B$2000,"NPS/CSAT调研",{LED}!$L$2:$L$2000,">=9",{LED}!$L$2:$L$2000,"<=10")', 'NPS 9-10分'),
        ('中立者', f'=COUNTIFS({LED}!$B$2:$B$2000,"NPS/CSAT调研",{LED}!$L$2:$L$2000,">=7",{LED}!$L$2:$L$2000,"<=8")', 'NPS 7-8分'),
        ('贬损者', f'=COUNTIFS({LED}!$B$2:$B$2000,"NPS/CSAT调研",{LED}!$L$2:$L$2000,"<=6")', 'NPS 0-6分'),
        ('NPS缺失', f'=COUNTIFS({LED}!$B$2:$B$2000,"NPS/CSAT调研",{LED}!$L$2:$L$2000,"")', 'NPS字段为空'),
    ]
    for i, (nm, f, note) in enumerate(nps_defs):
        row = nr + 2 + i
        ws.cell(row=row, column=1, value=nm)
        ws.cell(row=row, column=2, value=f)
        ws.cell(row=row, column=3, value=note)
    trow2 = nr + 6
    ws.cell(row=trow2, column=1, value='合计')
    ws.cell(row=trow2, column=2, value=f'=SUM(B{nr + 2}:B{nr + 5})')
    autowidth(ws, [18, 18, 12, 12, 14, 12, 16, 10])
    wrap_all(ws, min_row=2)

    # ---- Sheet4 判例说明 ----
    ws = wb.create_sheet('判例说明')
    write_title(ws, '归集清洗关键判例说明', 4)
    ws.append(['判例类型', '判例编号', '判例说明', '涉及记录'])
    style_header(ws, 2, 4)
    for row in build_case_rows(ledger, removed, merged_groups):
        ws.append(row)
    autowidth(ws, [16, 12, 100, 50])
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'

    # ---- Sheet5 口径说明 ----
    ws = wb.create_sheet('口径说明')
    write_title(ws, '归集口径与数据血缘说明', 3)
    ws.append(['口径项', '公式/定义', '依据'])
    style_header(ws, 2, 3)
    for row in [
        ['归集窗口', WINDOW_TXT + '（含首尾），以反馈发生时间为准', '附件05 R-01'],
        ['跨渠道去重', '非匿名客户+同SKU+同问题编码+时间差≤7天+不同渠道且双方在窗口内→合并；主渠道优先级 工单>评论>NPS>社媒>门店', '附件05 R-02'],
        ['问题分类编码', '标签映射→关键词（P04→P03→P01→P02→P07→P06→P05→P08）→P99待复核', '附件05 R-05/编码表'],
        ['情感编码', 'MIX>NEG>POS>结构化信号兜底；正面词前一字为不/没/无/未不计命中', '附件05 R-04'],
        ['质量校验', '窗口外→渠道内重复（同渠道+同规范化文本+同一时间戳）→系统/测试→垃圾/广告→空文本无效，先命中先剔除', '附件05 R-06'],
        ['NPS分层', '9-10推荐者/7-8中立者/0-6贬损者；仅统计主渠道=NPS/CSAT调研记录', '附件05 R-07'],
        ['数据血缘', '工单←附件01；评论←附件02；调研←附件03；社媒/门店←附件04；规则←附件05', '本台账'],
    ]:
        ws.append(row)
    autowidth(ws, [16, 90, 20])
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'

    wb.save(os.path.join(DEL, '2026Q1VOC反馈归集清洗台账.xlsx'))


def build_case_rows(ledger, removed, merged_groups):
    rows = []
    shown = 0
    for g in merged_groups:
        members = sorted(g, key=lambda i: (CH_PRIO[ALL_RECS[i]['ch']], ALL_RECS[i]['rid']))
        chans = '、'.join(dict.fromkeys(CH_NAME[ALL_RECS[i]['ch']] for i in members))
        cl = ALL_RECS[members[0]].get('cluster') or f'AUTO{shown}'
        rows.append(['跨渠道重复去重', cl,
                     f"同一客户{ALL_RECS[members[0]]['cust']}就{SKUS[ALL_RECS[members[0]]['sku']]}同一问题在{len(members)}个渠道重复反馈，"
                     f"按R-02合并为1条归集记录（{chans}），主渠道取优先级最高者，来源记录数={len(members)}。",
                     '；'.join(ALL_RECS[i]['rid'] for i in members)])
        shown += 1
    miss_filled = [r for r in ledger if not (r.get('cat_label') or '').strip()
                   and r['issue_code'] != 'P99'][:3]
    for r in miss_filled:
        rows.append(['编码缺失-关键词补编码', r['rid'],
                     f"{CH_NAME[r['ch']]}记录原始分类标签缺失，按R-05关键词规则编码为{r['issue_code']}{issue_name(r['issue_code'])}。",
                     f"{r['rid']}（{(r['text'] or '')[:30]}…）"])
    for r in [x for x in ledger if x['issue_code'] == 'P99'][:3]:
        rows.append(['编码缺失-P99待复核', r['rid'],
                     '原始标签缺失且文本关键词无法命中任何分类，按R-05编码为P99未分类待复核，进入人工复核队列，不并入P08。',
                     f"{r['rid']}（{(r['text'] or '')[:30]}…）"])
    for r in [x for x in ledger if x['sent'] == 'MIX'][:4]:
        rows.append(['情感混合-MIX', r['rid'],
                     '文本同时命中正面词表与负面/问题词表，按R-04编码为MIX；问题分类仍按负面问题维度编码。',
                     f"{r['rid']}（{(r['text'] or '')[:40]}…）"])
    for r, _ in [x for x in removed if x[1] == '窗口外'][:3]:
        rows.append(['时间窗外剔除', r['rid'],
                     f"反馈时间{r['t'][:10]}超出归集窗口{WINDOW_TXT}，按R-06a在质量校验阶段剔除。",
                     f"{r['rid']}（{r['t'][:10]}）"])
    for reason, label in [('垃圾/广告', '垃圾广告剔除'), ('渠道内重复', '渠道内重复剔除'),
                          ('系统/测试', '系统测试剔除'), ('空文本无效', '空文本剔除')]:
        for r, _ in [x for x in removed if x[1] == reason][:2]:
            rows.append([label, r['rid'],
                         f"按R-06判定剔除：{reason}（{(r['text'] or '（空）')[:36]}…）",
                         r['rid']])
    return rows


# ============================================================
# stats.json
# ============================================================
def build_stats(ledger, removed, merged_groups):
    raw_by_ch = {}
    for r in ALL_RECS:
        raw_by_ch[CH_NAME[r['ch']]] = raw_by_ch.get(CH_NAME[r['ch']], 0) + 1
    dedup_by_ch = {}
    cluster_list = []
    for k, g in enumerate(merged_groups, 1):
        members = sorted(g, key=lambda i: (CH_PRIO[ALL_RECS[i]['ch']], ALL_RECS[i]['rid']))
        canon = canon_index(g, ALL_RECS)
        for i in g:
            if i != canon:
                nm = CH_NAME[ALL_RECS[i]['ch']]
                dedup_by_ch[nm] = dedup_by_ch.get(nm, 0) + 1
        cluster_list.append(dict(
            cid=ALL_RECS[canon].get('cluster') or f'AUTO{k:02d}',
            cust=ALL_RECS[canon]['cust'], sku=ALL_RECS[canon]['sku'],
            issue=resolve_issue(ALL_RECS[canon]), size=len(g),
            channels=[CH_NAME[ALL_RECS[i]['ch']] for i in members],
            rids=[ALL_RECS[i]['rid'] for i in members],
            dates=sorted({ALL_RECS[i]['t'][:10] for i in members}),
        ))
    rem_by_reason, rem_by_ch = {}, {}
    for r, reason in removed:
        rem_by_reason[reason] = rem_by_reason.get(reason, 0) + 1
        nm = CH_NAME[r['ch']]
        rem_by_ch.setdefault(nm, {})
        rem_by_ch[nm][reason] = rem_by_ch[nm].get(reason, 0) + 1
    led_by_ch = {}
    for r in ledger:
        led_by_ch[CH_NAME[r['ch']]] = led_by_ch.get(CH_NAME[r['ch']], 0) + 1
    issue_dist, sent_dist = {}, {}
    for r in ledger:
        issue_dist[r['issue_code']] = issue_dist.get(r['issue_code'], 0) + 1
        sent_dist[r['sent']] = sent_dist.get(r['sent'], 0) + 1
    ch_issue = {}
    for r in ledger:
        ch_issue.setdefault(CH_NAME[r['ch']], {})
        ch_issue[CH_NAME[r['ch']]][r['issue_code']] = ch_issue[CH_NAME[r['ch']]].get(r['issue_code'], 0) + 1
    boundary = dict(
        win_out=sum(1 for r, rr in removed if rr == '窗口外'),
        spam=sum(1 for r, rr in removed if rr == '垃圾/广告'),
        within_dup=sum(1 for r, rr in removed if rr == '渠道内重复'),
        system=sum(1 for r, rr in removed if rr == '系统/测试'),
        empty=sum(1 for r, rr in removed if rr == '空文本无效'),
        p99=sum(1 for r in ledger if r['issue_code'] == 'P99'),
        mixed=sum(1 for r in ledger if r['sent'] == 'MIX'),
        merged_canonical=sum(1 for r in ledger if r['src_count'] > 1),
    )
    nps_rows = [r for r in ledger if CH_NAME[r['ch']] == 'NPS/CSAT调研']
    nps_dist = dict(
        promoters=sum(1 for r in nps_rows if r['nps'] is not None and r['nps'] >= 9),
        passives=sum(1 for r in nps_rows if r['nps'] is not None and 7 <= r['nps'] <= 8),
        detractors=sum(1 for r in nps_rows if r['nps'] is not None and r['nps'] <= 6),
        missing=sum(1 for r in nps_rows if r['nps'] is None),
    )
    examples = dict(
        dup_clusters=[c['cid'] for c in cluster_list],
        win_out=[r['rid'] for r, rr in removed if rr == '窗口外'][:5],
        spam=[r['rid'] for r, rr in removed if rr == '垃圾/广告'][:5],
        within_dup=[r['rid'] for r, rr in removed if rr == '渠道内重复'][:5],
        system=[r['rid'] for r, rr in removed if rr == '系统/测试'],
        empty=[r['rid'] for r, rr in removed if rr == '空文本无效'],
        p99=[r['rid'] for r in ledger if r['issue_code'] == 'P99'][:5],
        mixed=[r['rid'] for r in ledger if r['sent'] == 'MIX'][:8],
    )
    return dict(
        tid=TID,
        scenario='棉朵BloomBaby 2026Q1 五渠道VOC反馈归集清洗',
        window=WINDOW_TXT,
        channels=CH_NAMES,
        raw_total=len(ALL_RECS), raw_by_channel=raw_by_ch,
        dedup_removed=sum(len(g) - 1 for g in merged_groups),
        dedup_by_channel=dedup_by_ch,
        dedup_clusters=len(merged_groups), cluster_list=cluster_list,
        quality_removed=len(removed), quality_by_reason=rem_by_reason,
        quality_by_channel=rem_by_ch,
        ledger_total=len(ledger), ledger_by_channel=led_by_ch,
        issue_dist=issue_dist, issue_name=ISSUE,
        sentiment_dist=sent_dist,
        channel_issue_dist=ch_issue,
        boundary=boundary, nps_dist=nps_dist, examples=examples,
    )


# ============================================================
# 主流程
# ============================================================
def main():
    global ALL_RECS
    base = gen_tickets() + gen_reviews() + gen_surveys() + gen_social() + gen_store()
    ALL_RECS = base + inject_clusters() + inject_boundary()
    ALL_RECS.sort(key=lambda r: (r['ch'], r['rid']))

    ledger, removed, merged_groups = run_funnel(ALL_RECS)

    gen_attachments()
    gen_deliverable(ledger, removed, merged_groups)
    stats = build_stats(ledger, removed, merged_groups)
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', sp)
    print('raw_total=', stats['raw_total'],
          'dedup_removed=', stats['dedup_removed'],
          'quality_removed=', stats['quality_removed'],
          'ledger=', stats['ledger_total'])
    print('raw_by_channel=', json.dumps(stats['raw_by_channel'], ensure_ascii=False))
    print('dedup_by_channel=', json.dumps(stats['dedup_by_channel'], ensure_ascii=False))
    print('quality_by_reason=', json.dumps(stats['quality_by_reason'], ensure_ascii=False))
    print('ledger_by_channel=', json.dumps(stats['ledger_by_channel'], ensure_ascii=False))
    print('issue_dist=', json.dumps(stats['issue_dist'], ensure_ascii=False))
    print('sentiment_dist=', json.dumps(stats['sentiment_dist'], ensure_ascii=False))
    print('boundary=', json.dumps(stats['boundary'], ensure_ascii=False))
    print('nps_dist=', json.dumps(stats['nps_dist'], ensure_ascii=False))
    print('clusters=', stats['dedup_clusters'])
    for c in stats['cluster_list']:
        print(' ', c['cid'], c['cust'], c['sku'], c['issue'], 'size=', c['size'],
              c['channels'], c['dates'])


if __name__ == '__main__':
    main()
