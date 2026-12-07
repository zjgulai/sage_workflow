#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037497002856235 识别客户生命周期阶段（P2 meta_hit=false）
# 场景：棉朵BloomBaby客户运营中心，年货节（2026-01-10启动）前对80名客户做母婴人群特有
# 生命周期阶段识别（孕早中期/孕晚期/新生儿期0-6月/婴儿期7-12月/幼儿期13-36月/学龄前期3-6岁/
# 学龄期>6岁/未识别），档案判定优先、行为信号兜底，输出阶段×品类适配映射，判定基准日2026-01-09。
# 自包含：客户档案/订单/行为信号/规则全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
from collections import OrderedDict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BASE = dt.date(2026, 1, 9)          # 判定基准日（年货节启动前一日，周五）
SNAP = dt.date(2025, 10, 9)         # 上季阶段盘点快照基准日
ORD_START, ORD_END = dt.date(2025, 7, 1), dt.date(2026, 1, 8)
SIG_START, SIG_END = dt.date(2025, 10, 11), dt.date(2026, 1, 8)

STAGES = ['孕早中期', '孕晚期', '新生儿期', '婴儿期', '幼儿期', '学龄前期', '学龄期', '未识别']
STAGE_ORD = {s: i + 1 for i, s in enumerate(STAGES[:-1])}   # 未识别不参与冲突差值

# ============ 品类主数据（CC01~CC10） ============
CAT = OrderedDict([
    ('CC01', '孕产与待产用品'), ('CC02', '纸尿裤/拉拉裤'), ('CC03', '婴幼儿奶粉'),
    ('CC04', '辅食/零食'), ('CC05', '喂养用品'), ('CC06', '洗护护理'),
    ('CC07', '玩具/早教/绘本'), ('CC08', '童装/童鞋'), ('CC09', '出行/安全'),
    ('CC10', '寝居/家具'),
])
# 阶段×品类适配矩阵（MB-09）：(主推品类, 关联品类, 暂缓品类)
ADAPT = OrderedDict([
    ('孕早中期', (['CC01', 'CC10'], ['CC06', 'CC09'], ['CC02', 'CC03', 'CC04', 'CC05'])),
    ('孕晚期',   (['CC01', 'CC02', 'CC05', 'CC09', 'CC06'], ['CC03', 'CC10'], ['CC04', 'CC07', 'CC08'])),
    ('新生儿期', (['CC02', 'CC03', 'CC06', 'CC05'], ['CC09', 'CC10'], ['CC04', 'CC08'])),
    ('婴儿期',   (['CC04', 'CC02', 'CC03', 'CC05', 'CC07'], ['CC08', 'CC06'], ['CC01'])),
    ('幼儿期',   (['CC02', 'CC03', 'CC07', 'CC08', 'CC04'], ['CC09', 'CC06', 'CC05'], ['CC01', 'CC10'])),
    ('学龄前期', (['CC07', 'CC08', 'CC09', 'CC04'], ['CC05', 'CC10'], ['CC01', 'CC02', 'CC03'])),
    ('学龄期',   (['CC07', 'CC08'], ['CC05', 'CC04'], ['CC01', 'CC02', 'CC03'])),
    ('未识别',   (['CC06', 'CC10'], ['CC07', 'CC04'], [])),
])

# ============ 客户与宝宝档案（附件01，80名） ============
# (cid, 注册渠道, 会员等级, 建档来源, 预产期|'', 宝宝1出生|'', 宝宝2出生|'', 档案置信)
CHS = ['Amazon US', '独立站', 'TikTok Shop', '天猫国际', 'Amazon DE', '京东国际',
       'Mercado Libre', '线下门店', 'Amazon UK', 'TikTok Shop UK']
LV = ['普通会员', '银卡会员', '金卡会员', '铂金会员']
CUST = []


def add(n, ptype, d1='', d2=''):
    """ptype: 'EDD'|'BIRTH'|'NONE'; d1=预产期或出生日期; d2=二宝出生日期"""
    i = len(CUST) + 1
    cid = f'CU-{i:03d}'
    ch = CHS[(i - 1) % 10]
    lv = LV[(i * 7) % 4]
    if ptype == 'EDD':
        src, edd, b1, b2 = '宝宝信息卡', d1, '', ''
        conf = '完整' if i % 6 else '待补'
    elif ptype == 'BIRTH':
        src, edd, b1, b2 = '会员问卷', '', d1, d2
        conf = '完整' if i % 7 else '待补'
    else:
        src, edd, b1, b2, conf = '未建档', '', '', '', '缺失'
    CUST.append(dict(cid=cid, ch=ch, lv=lv, src=src, edd=edd, b1=b1, b2=b2,
                     conf=conf, ptype=ptype))


# -- 孕早中期 7：距预产期85~196天（EDC 2026-04-05~07-10） --
for e in ['2026-04-05', '2026-04-15', '2026-04-30', '2026-05-15',
          '2026-06-01', '2026-06-20', '2026-07-10']:
    add(1, 'EDD', e)
# -- 孕晚期 11：距预产期0~84天（EDC 2026-01-12~04-02） --
for e in ['2026-01-12', '2026-01-18', '2026-01-25', '2026-02-01', '2026-02-10',
          '2026-02-20', '2026-03-01', '2026-03-10', '2026-03-18', '2026-03-26',
          '2026-04-02']:
    add(1, 'EDD', e)
# -- 新生儿期 12：出生0~183天（11出生 + CU-030 预产期已过期推算） --
for b in ['2025-07-10', '2025-07-25', '2025-08-08', '2025-08-22', '2025-09-10',
          '2025-09-26', '2025-10-05', '2025-10-21', '2025-11-08', '2025-12-12']:
    add(1, 'BIRTH', b)
add(1, 'BIRTH', '2025-11-15', '2022-04-11')      # CU-028 多孩（小宝新生儿+大宝学龄前）
add(1, 'EDD', '2025-11-20')                      # CU-029 预产期已过期→推算新生儿期（待复核）
# -- 婴儿期 13：出生184~365天（12出生 + CU-043 预产期推算） --
for b in ['2025-07-09', '2025-06-28', '2025-06-10', '2025-05-22', '2025-05-05',
          '2025-04-18', '2025-04-02', '2025-03-02', '2025-02-14', '2025-01-25',
          '2025-01-09']:
    add(1, 'BIRTH', b)
add(1, 'BIRTH', '2025-03-18', '2023-11-15')      # CU-042 多孩（小宝婴儿+大宝幼儿）
add(1, 'EDD', '2025-06-15')                      # CU-043 预产期已过期→推算婴儿期（待复核）
# -- 幼儿期 20：出生366~1096天 --
for b in ['2025-01-08', '2024-12-20', '2024-11-30', '2024-11-08', '2024-10-15',
          '2024-09-25', '2024-09-02', '2024-08-12', '2024-07-20', '2024-06-28',
          '2024-06-05', '2024-05-12', '2024-04-20', '2024-03-15', '2024-02-28',
          '2024-02-05', '2023-12-05', '2023-08-18', '2023-01-09']:
    add(1, 'BIRTH', b)
add(1, 'BIRTH', '2023-06-10', '2021-05-22')      # CU-063 多孩（小宝幼儿+大宝学龄前）
# -- 学龄前期 9：出生1097~2191天 --
for b in ['2023-01-08', '2022-11-15', '2022-09-08', '2022-06-15', '2022-03-22',
          '2021-12-10', '2021-07-28', '2021-03-15', '2020-01-10']:
    add(1, 'BIRTH', b)
# -- 学龄期 2：出生≥2192天 --
add(1, 'BIRTH', '2020-01-09')
add(1, 'BIRTH', '2019-11-20')
# -- 无档案 6 --
for _ in range(6):
    add(1, 'NONE')
assert len(CUST) == 80, len(CUST)
CUST[57]['b2'] = '2022-02-10'                    # CU-058 多孩（小宝幼儿+大宝学龄前）

# 特例标记
MULTI = [c['cid'] for c in CUST if c['b2']]                       # 多孩家庭
EDD_EST = [c['cid'] for c in CUST if c['edd'] and
           dt.date.fromisoformat(c['edd']) < BASE]                # 预产期过期推算
CONFLICT = ['CU-056', 'CU-024', 'CU-070']                        # 档案阶段 vs 行为阶段差≥2
NO_PROFILE = [c['cid'] for c in CUST if c['ptype'] == 'NONE']    # CU-075~080

# ============ 阶段判定引擎（MB-01~08） ============
def parse(s):
    return dt.date.fromisoformat(s) if s else None


def stage_by_days(days):
    """按出生后天数分档（MB-03）"""
    if days <= 183:
        return '新生儿期'
    if days <= 365:
        return '婴儿期'
    if days <= 1096:
        return '幼儿期'
    if days <= 2191:
        return '学龄前期'
    return '学龄期'


def profile_stage(c, base):
    """档案判定：返回(阶段, 依据, 标记list, 年龄/孕周参数)"""
    marks = []
    if c['ptype'] == 'NONE':
        return None, '无档案宝宝信息', marks, None
    if c['edd']:
        edd = parse(c['edd'])
        d2e = (edd - base).days
        if d2e >= 0:
            st = '孕晚期' if d2e <= 84 else '孕早中期'
            return st, f'预产期{edd}（距{d2e}天）', marks, d2e
        # MB-04 预产期已过期且未更新出生日期→按EDC推算出生
        days = (base - edd).days
        marks.append('预产期推算')
        return stage_by_days(days), f'预产期{edd}已过{d2e*-1}天，按EDC推算出生（待复核）', marks, days
    # 出生日期（多孩按最小年龄宝宝）
    b1 = parse(c['b1'])
    days1 = (base - b1).days
    if c['b2']:
        b2 = parse(c['b2'])
        days2 = (base - b2).days
        marks.append('多孩家庭')
        youngest = min(days1, days2)
        st = stage_by_days(youngest)
        return st, f'双宝：小宝{max(b1, b2)}（{youngest}天）/大宝{min(b1, b2)}', marks, youngest
    return stage_by_days(days1), f'出生{b1}（{days1}天）', marks, days1


# ============ 行为信号（附件04）：关键词→阶段映射（MB-06） ============
KW_MAP = OrderedDict([
    ('孕早中期', ['孕妇装', '孕期DHA营养', '防辐射服', '孕妇枕']),
    ('孕晚期',   ['待产包', 'NB纸尿裤', '新生儿礼盒', '婴儿车', '安全座椅']),
    ('新生儿期', ['一段奶粉', '安抚奶嘴', '新生儿洗护', 'S码纸尿裤', '婴儿背带']),
    ('婴儿期',   ['辅食米粉', '学饮杯', '二段奶粉', '爬行垫', '牙胶']),
    ('幼儿期',   ['拉拉裤', '三段奶粉', '积木', '童鞋', '儿童绘本']),
    ('学龄前期', ['儿童书包', '水彩笔', '儿童自行车', '儿童床品', '益智桌游']),
    ('学龄期',   ['大童书包', '教辅书']),
])
STRENGTH = {'搜索': 3, '加购': 3, '咨询': 3, '浏览多次': 2, '浏览单次': 1}
SIG_TYPE = ['搜索', '浏览多次', '加购', '咨询', '浏览单次']

# 显式信号（无档案推断3人 + 弱信号2人 + 冲突3人）
EXPLICIT_SIG = {
    'CU-075': [('2025-11-20', '搜索', '一段奶粉'), ('2025-12-05', '浏览多次', '安抚奶嘴'),
               ('2025-12-28', '加购', 'S码纸尿裤')],                                   # →新生儿期 8分
    'CU-076': [('2025-11-15', '搜索', '拉拉裤'), ('2025-12-02', '咨询', '三段奶粉'),
               ('2025-12-30', '浏览多次', '积木')],                                    # →幼儿期 8分
    'CU-077': [('2025-12-01', '搜索', '待产包'), ('2025-12-18', '浏览多次', 'NB纸尿裤'),
               ('2026-01-05', '浏览单次', '婴儿车')],                                  # →孕晚期 6分
    'CU-078': [('2025-12-10', '浏览单次', '水彩笔'), ('2026-01-03', '浏览单次', '益智桌游')],  # →学龄前2分<4未识别
    'CU-079': [('2025-12-22', '浏览多次', '童鞋')],                                    # →幼儿期2分<4未识别
    'CU-056': [('2025-11-25', '搜索', '待产包'), ('2025-12-12', '加购', '孕妇装'),
               ('2025-12-29', '咨询', 'NB纸尿裤')],                                    # 档案幼儿期 vs 孕晚9分→冲突
    'CU-024': [('2025-12-08', '搜索', '儿童自行车'), ('2025-12-26', '加购', '儿童书包')],  # 档案新生儿期 vs 学龄前6分→冲突
    'CU-070': [('2025-11-30', '搜索', '一段奶粉'), ('2025-12-20', '加购', '安抚奶嘴')],   # 档案学龄前 vs 新生儿期6分→冲突
}

# 其余客户生成阶段一致信号：客户序号的确定性规则
SIGNALS = []
_sig_id = [0]


def sig(cust_idx, cid, stage, kws=None):
    """为该客户生成1~3条阶段一致信号"""
    if cid in EXPLICIT_SIG:
        for d, t, k in EXPLICIT_SIG[cid]:
            _sig_id[0] += 1
            kw_stage = next(s for s, pool in KW_MAP.items() if k in pool)
            SIGNALS.append(dict(sid=f'SG-{_sig_id[0]:03d}', cid=cid, date=d,
                                touch=['App内搜索', '小程序', '独立站', '天猫国际'][cust_idx % 4],
                                type=t, kw=k, kw_stage=kw_stage,
                                strength=STRENGTH[t]))
        return
    if not kws:
        return
    n = 1 + cust_idx % 3                       # 1~3条
    for k in range(n):
        kw = kws[(cust_idx + k) % len(kws)]
        days_back = (cust_idx * 7 + k * 19) % 88 + 1
        d = SIG_END - dt.timedelta(days=days_back)
        t = SIG_TYPE[(cust_idx + k) % 5]
        _sig_id[0] += 1
        SIGNALS.append(dict(sid=f'SG-{_sig_id[0]:03d}', cid=cid, date=str(d),
                            touch=['App内搜索', '小程序', '独立站', '天猫国际'][cust_idx % 4],
                            type=t, kw=kw, kw_stage=stage,
                            strength=STRENGTH[t]))


def signal_stage(cid):
    """行为信号打分→(推断阶段|None, 各阶段得分)"""
    score = {s: 0 for s in STAGES[:-1]}
    for r in SIGNALS:
        if r['cid'] == cid:
            score[r['kw_stage']] += r['strength']
    if not any(score.values()):
        return None, score
    best = max(score, key=lambda s: (score[s], -STAGE_ORD[s]))
    return (best if score[best] >= 4 else None), score   # MB-07 采纳阈值≥4


# ============ 订单生成（附件02）：按真实/推断阶段的品类购买结构 ============
# stage -> [(cc, sku, 基准价)]
BAG = {
    '孕早中期': [('CC01', '孕妇装', 45.9), ('CC01', '孕期DHA营养', 39.9),
               ('CC10', '孕妇枕', 59.0), ('CC06', '孕产妇洗护', 24.9)],
    '孕晚期':   [('CC01', '待产包全套', 89.0), ('CC02', 'NB-DB03纸尿裤NB码', 32.9),
               ('CC05', 'PPSU奶瓶', 29.9), ('CC09', '婴儿车BB-1000V2', 219.0),
               ('CC06', '新生儿洗护套装', 34.9), ('CC02', 'NB-DB02纸尿裤S码', 36.9)],
    '新生儿期': [('CC02', 'NB-DB02纸尿裤S码', 36.9), ('CC03', '一段奶粉', 68.0),
               ('CC06', '婴儿洗发沐浴', 19.9), ('CC05', 'PPSU奶瓶', 29.9),
               ('CC02', 'NB-DB02纸尿裤M码', 42.9)],
    '婴儿期':   [('CC04', '高铁米粉', 22.5), ('CC02', 'NB-DB02纸尿裤L码', 48.9),
               ('CC03', '二段奶粉', 72.0), ('CC05', '学饮杯', 26.9),
               ('CC07', '牙胶', 15.9), ('CC04', '果泥', 18.5)],
    '幼儿期':   [('CC02', '拉拉裤XL', 52.9), ('CC03', '三段奶粉', 75.0),
               ('CC07', '大颗粒积木', 49.9), ('CC08', '童装T恤', 35.0),
               ('CC04', '儿童山楂条', 16.9), ('CC08', '学步鞋', 59.0)],
    '学龄前期': [('CC07', '益智桌游', 45.0), ('CC08', '儿童外套', 69.0),
               ('CC09', '儿童自行车', 159.0), ('CC04', '溶豆', 15.9),
               ('CC07', '水彩笔套装', 24.9)],
    '学龄期':   [('CC07', '教辅书', 32.0), ('CC08', '大童外套', 79.0),
               ('CC04', '儿童山楂条', 16.9)],
    '未识别':   [('CC06', '洗手液', 12.9), ('CC10', '儿童床品', 99.0),
               ('CC04', '溶豆', 15.9)],
}
# 二宝叠加购买（多孩家庭追加1~2条大宝阶段品类）
BAG2 = {
    '幼儿期':   [('CC02', '拉拉裤XL', 52.9), ('CC07', '儿童绘本', 22.0)],
    '学龄前期': [('CC07', '儿童绘本', 22.0), ('CC08', '童装T恤', 35.0)],
    '学龄期':   [('CC08', '大童外套', 79.0)],
}

# 阶段外偏离购买（真实噪声：二胎信号/送礼/跨阶段囤货），每阶段至少1条，验证命中率非满分
OFF = {
    '孕早中期': ('CC04', '溶豆', 15.9),
    '孕晚期':   ('CC08', '童装T恤', 35.0),
    '新生儿期': ('CC08', '婴儿连体衣', 39.0),
    '婴儿期':   ('CC01', '孕妇装', 45.9),
    '幼儿期':   ('CC10', '儿童床品', 99.0),
    '学龄前期': ('CC02', '拉拉裤XL', 52.9),
    '学龄期':   ('CC02', 'NB-DB02纸尿裤S码', 36.9),
}
# 冲突客户 CU-056（幼儿期档案+孕晚期行为=二胎孕期中）追加孕产订单；CU-073 学龄期送礼单
EXTRA_ORDER = {'CU-056': ('CC01', '待产包全套', 89.0),
               'CU-073': ('CC02', 'NB-DB02纸尿裤S码', 36.9)}

ORDERS = []
_oid = [0]
for idx, c in enumerate(CUST, 1):
    pst, basis, marks, param = profile_stage(c, BASE)
    c.update(dict(pstage=pst, pbasis=basis, pmarks=marks, pparam=param))
    # 设计购买结构阶段：无档案→显式信号推断阶段或'未识别'；推算→推算阶段
    if c['ptype'] == 'NONE':
        dst = {'CU-075': '新生儿期', 'CU-076': '幼儿期', 'CU-077': '孕晚期'}.get(c['cid'], '未识别')
    else:
        dst = pst
    bag = list(BAG.get(dst, BAG['未识别']))
    if c['cid'] in MULTI:
        # 大宝阶段品类追加
        days2 = (BASE - parse(c['b2'])).days
        bag += BAG2.get(stage_by_days(days2), [])[:1 + idx % 2]
    # 单量 3~len(bag)
    n = min(len(bag), 3 + idx % 4)
    sel = bag[:n]
    if c['cid'] in EXTRA_ORDER:
        sel.append(EXTRA_ORDER[c['cid']])
    if idx % 4 == 0 and dst in OFF:
        sel.append(OFF[dst])
    for j, (cc, sku, pr) in enumerate(sel, 1):
        days_back = (idx * 13 + j * 41) % 180 + 1
        d = ORD_END - dt.timedelta(days=days_back)
        if d < ORD_START:
            d = ORD_START
        amt = round(pr * (1 + ((idx + j) % 5) * 0.06) * (1 + (j % 3) * 0.5), 2)
        _oid[0] += 1
        ORDERS.append(dict(oid=f'SO-{_oid[0]:04d}', cid=c['cid'], date=str(d),
                           cc=cc, cc_name=CAT[cc], sku=sku, amt=amt,
                           qty=1 + (idx + j) % 3,
                           ch=c['ch']))

# ============ 行为信号生成 ============
for idx, c in enumerate(CUST, 1):
    cid = c['cid']
    if cid in EXPLICIT_SIG:
        sig(idx, cid, None)
    elif c['ptype'] == 'NONE':
        continue                                   # CU-080 无信号
    elif idx % 3 != 0:                             # 约2/3客户有信号
        kws = KW_MAP.get(c['pstage'], [])
        # 多孩家庭只取小宝阶段词，避免误冲突
        sig(idx, cid, c['pstage'], kws)

# ============ 最终阶段判定（MB-01~08） ============
for c in CUST:
    sig_st, sig_score = signal_stage(c['cid'])
    c['sig_score'] = sig_score
    c['sig_stage'] = sig_st
    flags = list(c['pmarks'])
    if c['pstage']:
        final, basis = c['pstage'], c['pbasis']
        if sig_st and abs(STAGE_ORD[c['pstage']] - STAGE_ORD[sig_st]) >= 2:
            flags.append('阶段冲突')
    elif sig_st:
        final, basis = sig_st, '无档案→行为信号推断（得分≥4）'
    else:
        final, basis = '未识别', '无档案且行为信号不足（最高分<4）'
    c['final'] = final
    c['basis'] = basis
    c['flags'] = flags
    c['review'] = '待复核' if ('阶段冲突' in flags or '预产期推算' in flags) else ''
    if final == '未识别':
        c['review'] = '建档补全'

# ============ 汇总统计 ============
dist = OrderedDict((s, 0) for s in STAGES)
for c in CUST:
    dist[c['final']] += 1
N = len(CUST)

# 上季快照（同口径档案判定@2025-10-09，行为窗口不适用→按档案口径，无档案记未识别）
snap = OrderedDict((s, 0) for s in STAGES)
for c in CUST:
    st, _, _, _ = profile_stage(c, SNAP)
    snap[st or '未识别'] += 1

# 判定依据分布
n_profile = sum(1 for c in CUST if c['pstage'])
n_inferred = sum(1 for c in CUST if not c['pstage'] and c['final'] != '未识别')
n_unident = dist['未识别']
n_review = sum(1 for c in CUST if c['review'] == '待复核')
n_est = len(EDD_EST)
n_conflict = len(CONFLICT)
n_multi = len(MULTI)

# 阶段×品类命中率：各阶段客户订单中命中主推∪关联品类的订单占比
hit = OrderedDict()
for s in STAGES[:-1]:
    custs = [c for c in CUST if c['final'] == s]
    ords = [o for o in ORDERS if o['cid'] in {c['cid'] for c in custs}]
    if not ords:
        hit[s] = dict(n=len(custs), orders=0, hit=0, rate=None)
        continue
    ok = sum(1 for o in ords if o['cc'] in ADAPT[s][0] + ADAPT[s][1])
    hit[s] = dict(n=len(custs), orders=len(ords), hit=ok,
                  rate=round(ok / len(ords) * 100, 1))
overall_rate = round(
    sum(h['hit'] for h in hit.values()) /
    max(1, sum(h['orders'] for h in hit.values())) * 100, 1)

# MB-10 阈值判定
unident_pct = round(n_unident / N * 100, 1)
review_pct = round(n_review / N * 100, 1)
t1 = '正常' if unident_pct < 10 else ('黄色关注' if unident_pct <= 15 else '红色预警')
t2 = '正常' if review_pct < 8 else ('黄色关注' if review_pct <= 12 else '红色预警')
t3 = '正常' if overall_rate >= 70 else ('黄色关注' if overall_rate >= 60 else '红色预警')

print('=== 阶段分布@2026-01-09 ===')
for s in STAGES:
    print(f'{s}: {dist[s]} ({round(dist[s]/N*100,1)}%)  上季{snap[s]}')
print(f'判定依据: 档案{n_profile} 行为推断{n_inferred} 未识别{n_unident}')
print(f'标记: 多孩{n_multi} {MULTI} | 推算{n_est} {EDD_EST} | 冲突{n_conflict} {CONFLICT}')
print(f'复核{n_review}({review_pct}%) 未识别率{unident_pct}%')
print(f'命中率: 总体{overall_rate}%')
for s in STAGES[:-1]:
    print(f'  {s}: {hit[s]}')
print(f'订单数={len(ORDERS)} 信号数={len(SIGNALS)}')
print(f'阈值: T1未识别率{t1} T2复核率{t2} T3命中率{t3}')

# ============ 附件01 客户与宝宝档案 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户与宝宝档案'
write_title(ws, '棉朵BloomBaby · 附件01 客户与宝宝档案（CRM导出，判定基准日2026-01-09）', 9)
ws.append([])
hdr = ['客户ID', '注册渠道', '会员等级', '建档来源', '预产期', '宝宝1出生日期',
       '宝宝2出生日期', '档案置信度', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CUST:
    note = '二宝家庭' if c['b2'] else ('预产期已过期待复核' if c['edd'] and parse(c['edd']) < BASE else '')
    ws.append([c['cid'], c['ch'], c['lv'], c['src'], c['edd'] or '—',
               c['b1'] or '—', c['b2'] or '—', c['conf'], note])
autowidth(ws, [9, 15, 10, 11, 12, 13, 13, 10, 18])
wrap_all(ws, ws.max_row - len(CUST) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('建档来源', '宝宝信息卡=下单页宝宝信息登记；会员问卷=入会问卷回填；客服登记=人工补录；未建档=无任何宝宝信息记录'),
    ('档案置信度', '完整=字段齐全且近90天有校验；待补=字段齐全但超180天未复核；缺失=未建档'),
    ('预产期口径', '预产期（EDC）为未来日期表示在孕；预产期已过且未回填出生日期者按MB-04推算处理并标记待复核'),
    ('二宝家庭', '宝宝2出生日期非空为多孩家庭，阶段判定按最小孩子月龄（MB-05），品类适配叠加二宝阶段品类'),
    ('数据范围', '全量80名2025-12活跃客户（近90天有登录/下单/互动任一行为），未含沉睡流失客户'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_客户与宝宝档案.xlsx')); print('att01 done')

# ============ 附件02 客户订单明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单明细'
write_title(ws, '棉朵BloomBaby · 附件02 客户订单明细（2025-07-01~2026-01-08，USD口径）', 8)
ws.append([])
hdr = ['订单号', '客户ID', '下单日期', '品类编码', '品类名称', 'SKU', '金额(USD)', '件数']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for o in sorted(ORDERS, key=lambda x: (x['cid'], x['date'])):
    ws.append([o['oid'], o['cid'], o['date'], o['cc'], o['cc_name'], o['sku'], o['amt'], o['qty']])
autowidth(ws, [11, 9, 12, 9, 14, 20, 11, 7])
wrap_all(ws, ws.max_row - len(ORDERS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('金额口径', 'USD口径，跨境订单已按2025-12均值汇率折算（USD/CNY7.10、EUR/CNY7.80、MXN/CNY0.41）'),
    ('品类编码', 'CC01~CC10母婴十品类，品类名称见品类名称列；SKU为最小售卖单位示例'),
    ('覆盖范围', '80名客户近27周全量订单%d笔，无截断；下单渠道与客户注册渠道一致' % len(ORDERS)),
    ('用途', '阶段判定的辅助证据与品类适配命中率验证（MB-09），不单独决定阶段归属'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_客户订单明细.xlsx')); print('att02 done')

# ============ 附件03 母婴阶段识别规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '识别规则'
write_title(ws, '棉朵BloomBaby · 附件03 母婴客户生命周期阶段识别规则（MB-01~10，2026-01-09版）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '输出/处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
    ['MB-01', '判定优先级', '①档案宝宝信息（出生日期/预产期）为P0主依据；②无档案信息→行为信号推断（P1）；③档案阶段与行为最强阶段序号差≥2→阶段以档案为准并标记"阶段冲突"待复核；每客户仅归属一个最终阶段', '最终阶段+标记'],
    ['MB-02', '孕期判定', '距预产期天数=预产期-判定基准日：0~84天→孕晚期（孕周≥28）；85~280天→孕早中期；>280天→标记待复核', '孕期阶段'],
    ['MB-03', '婴幼月龄判定', '出生后天数=判定基准日-出生日期：0~183天→新生儿期（0-6月）；184~365天→婴儿期（7-12月）；366~1096天→幼儿期（1-3岁）；1097~2191天→学龄前期（3-6岁）；≥2192天→学龄期（>6岁，出母婴核心段）', '婴幼阶段'],
    ['MB-04', '预产期过期处理', '预产期已过且未回填出生日期→按预产期推算出生日期并判阶段，标记"预产期推算"入复核队列', '推算阶段+复核标记'],
    ['MB-05', '多孩家庭', '宝宝2出生日期非空→按最小孩子月龄判定主阶段，标记"多孩家庭"；品类适配在主推上叠加二宝阶段关联品类', '主阶段+多孩标记'],
    ['MB-06', '行为信号→阶段映射', '近90天（2025-10-11~2026-01-08）搜索/加购/咨询/浏览关键词按"关键词→阶段映射表"归集；信号强度：搜索/加购/咨询=强3分、浏览多次=中2分、浏览单次=弱1分；阶段得分=Σ信号强度', '各阶段得分'],
    ['MB-07', '行为推断采纳阈值', '无档案客户：最高得分阶段≥4分→采纳为该阶段（判定依据=行为推断）；<4分或无信号→未识别；有档案客户行为得分仅用于冲突校验', '推断阶段/未识别'],
    ['MB-08', '冲突复核', '档案阶段序号与行为最高得分阶段序号差≥2→标记"阶段冲突"入复核队列（疑似二胎/信息过期）；差<2视为正常波动不标记', '冲突清单'],
    ['MB-09', '品类适配矩阵', '各阶段主推/关联/暂缓品类见附件05矩阵表；适配命中率=阶段客户订单中命中主推∪关联品类订单数÷该阶段总订单数', '适配映射输出'],
    ['MB-10', '监控阈值', '未识别率=未识别客户数÷80：<10%正常、10~15%黄色关注、>15%红色预警；复核标记率<8%正常、8~12%黄色、>12%红色；整体适配命中率≥70%正常、60~70%黄色、<60%红色', '阈值判定'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 18, 100, 20]); wrap_all(ws, ws.max_row - len(rules) + 1)
ws2 = wb.create_sheet('关键词映射表')
ws2.append(['阶段', '信号关键词（映射输入）', '信号强度定义']); style_header(ws2, 1, 3)
for s in STAGES[:-1]:
    ws2.append([s, '、'.join(KW_MAP[s]),
                '搜索/加购/咨询=强(3分)；浏览多次=中(2分)；浏览单次=弱(1分)'])
autowidth(ws2, [12, 60, 60]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_母婴阶段识别规则.xlsx')); print('att03 done')

# ============ 附件04 客户行为信号记录 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '行为信号记录'
write_title(ws, '棉朵BloomBaby · 附件04 客户行为信号记录（近90天 2025-10-11~2026-01-08）', 8)
ws.append([])
hdr = ['信号ID', '客户ID', '日期', '触点', '信号类型', '关键词/对象', '信号强度', '强度分']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in sorted(SIGNALS, key=lambda x: (x['cid'], x['date'])):
    ws.append([r['sid'], r['cid'], r['date'], r['touch'], r['type'], r['kw'],
               '强' if r['strength'] == 3 else ('中' if r['strength'] == 2 else '弱'),
               r['strength']])
autowidth(ws, [9, 9, 12, 11, 10, 16, 9, 8])
wrap_all(ws, ws.max_row - len(SIGNALS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('采集范围', '近90天App/小程序/独立站/天猫国际触点行为日志，覆盖搜索/加购/咨询/浏览四类行为'),
    ('强度口径', '搜索/加购/咨询=强(3分)、浏览多次(≥3次)=中(2分)、浏览单次(1-2次)=弱(1分)，MB-06'),
    ('映射口径', '关键词→阶段映射按附件03映射表执行；本表不提供阶段列，阶段归属由判定方计算'),
    ('无信号客户', '未出现的客户ID近90天无有效行为信号；无档案且无信号→未识别（MB-07）'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_客户行为信号记录.xlsx')); print('att04 done')

# ============ 附件05 阶段品类适配矩阵与上季基线 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '阶段品类适配矩阵'
write_title(ws, '棉朵BloomBaby · 附件05 阶段×品类适配矩阵与上季基线（MB-09/10，2026-01-09）', 5)
ws.append([])
hdr = ['阶段', '主推品类（年货节资源位）', '关联品类', '暂缓品类', '触达要点']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
TOUCH = {
    '孕早中期': '孕期营养/待产知识内容种草，待产包预售收藏引导',
    '孕晚期': '待产包+新生儿备货清单强推，年货节囤货券前置发放',
    '新生儿期': '纸尿裤/一段奶粉订阅补货提醒，年货节囤货组合装',
    '婴儿期': '辅食添加内容+二段奶粉转段提醒，学饮杯/餐具连带',
    '幼儿期': '拉拉裤/三段奶粉囤货装，绘本玩具年货礼盒',
    '学龄前期': '益智玩具/童装年货礼盒，出行大件分期',
    '学龄期': '学习用品/大童装，触达降级并观察流失',
    '未识别': '宝宝信息建档问卷+全品类通用券，先补档再适配',
}
for s in STAGES:
    p, r, h = ADAPT[s]
    ws.append([s, '、'.join(f'{c} {CAT[c]}' for c in p),
               '、'.join(f'{c} {CAT[c]}' for c in r) or '—',
               '、'.join(f'{c} {CAT[c]}' for c in h) or '—', TOUCH[s]])
autowidth(ws, [12, 46, 30, 34, 50]); wrap_all(ws, ws.max_row - len(STAGES) + 1)
ws2 = wb.create_sheet('上季阶段基线')
ws2.append(['阶段', '客户数(2025-10-09)', '占比(%)']); style_header(ws2, 1, 3)
for s in STAGES:
    ws2.append([s, snap[s], round(snap[s] / N * 100, 1)])
ws2.append(['合计', N, 100.0])
autowidth(ws2, [12, 18, 10]); wrap_all(ws2, 2)
ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
    ('矩阵口径', '主推=年货节资源位与主推券定向品类；关联=连带/凑单推荐；暂缓=暂不投放该阶段触达'),
    ('上季基线', 'CRM系统按MB-01~05档案口径在2025-10-09基准日生成的阶段分布快照（占比分母=80），用于环比观察迁移；无档案客户记未识别'),
    ('年货节窗口', '年货节2026-01-10~2026-02-17，本识别结果作为分阶段触达与券包配置输入'),
    ('命中率口径', '适配命中率=阶段客户近27周订单中命中主推∪关联品类的订单数÷该阶段总订单数（MB-09）'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件05_阶段品类适配矩阵与基线.xlsx')); print('att05 done')

# ============ deliverable《2026年货节母婴客户阶段识别与品类适配报告.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '阶段判定明细'
write_title(ws, '棉朵BloomBaby · 母婴客户阶段识别报告 · 阶段判定明细（80名客户，基准日2026-01-09）', 12)
ws.append([])
hdr = ['客户ID', '注册渠道', '会员等级', '建档来源', '预产期', '宝宝1出生', '宝宝2出生',
       '档案阶段', '行为推断阶段', '最终阶段', '标记', '复核队列']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CUST:
    ws.append([c['cid'], c['ch'], c['lv'], c['src'], c['edd'] or '—',
               c['b1'] or '—', c['b2'] or '—', c['pstage'] or '—',
               c['sig_stage'] or '—', c['final'],
               '、'.join(c['flags']) or '—', c['review'] or '—'])
autowidth(ws, [9, 15, 10, 10, 12, 12, 12, 10, 12, 10, 16, 10])
wrap_all(ws, ws.max_row - len(CUST) + 1)

ws2 = wb.create_sheet('阶段分布与环比')
write_title(ws2, '棉朵BloomBaby · 阶段分布与环比（占比分母=80）', 6)
ws2.append([])
hdr = ['阶段', '2025-10-09客户数', '2026-01-09客户数', '环比变动', '2026-01-09占比(%)', '判定依据说明']
ws2.append(hdr); style_header(ws2, ws2.max_row, len(hdr))
for s in STAGES:
    ws2.append([s, snap[s], dist[s], dist[s] - snap[s],
                round(dist[s] / N * 100, 1), '档案判定+行为推断合并口径'])
ws2.append(['合计', N, N, 0, 100.0, ''])
autowidth(ws2, [12, 18, 18, 12, 18, 30]); wrap_all(ws2, ws2.max_row - len(STAGES) - 1 + 1)

ws3 = wb.create_sheet('阶段品类适配映射')
write_title(ws3, '棉朵BloomBaby · 阶段×品类适配映射（MB-09，年货节触达输入）', 7)
ws3.append([])
hdr = ['阶段', '客户数', '主推品类', '关联品类', '暂缓品类', '适配命中率(%)', '触达要点']
ws3.append(hdr); style_header(ws3, ws3.max_row, len(hdr))
for s in STAGES:
    p, r, h = ADAPT[s]
    ws3.append([s, dist[s], '、'.join(f'{c} {CAT[c]}' for c in p),
                '、'.join(f'{c} {CAT[c]}' for c in r) or '—',
                '、'.join(f'{c} {CAT[c]}' for c in h) or '—',
                hit.get(s, {}).get('rate') or '—', TOUCH[s]])
autowidth(ws3, [12, 9, 46, 30, 34, 14, 50])
wrap_all(ws3, ws3.max_row - len(STAGES) + 1)

ws4 = wb.create_sheet('品类购买一致性验证')
write_title(ws4, '棉朵BloomBaby · 品类购买一致性验证（订单品类 vs 阶段适配矩阵）', 6)
ws4.append([])
hdr = ['阶段', '客户数', '订单数', '命中订单数', '适配命中率(%)', '说明']
ws4.append(hdr); style_header(ws4, ws4.max_row, len(hdr))
for s in STAGES[:-1]:
    h = hit[s]
    ws4.append([s, h['n'], h['orders'], h['hit'], h['rate'] if h['rate'] is not None else '—',
                '命中=订单品类∈主推∪关联（MB-09）'])
ws4.append(['整体', N - n_unident, sum(h['orders'] for h in hit.values()),
            sum(h['hit'] for h in hit.values()), overall_rate, '未识别客户不计入'])
autowidth(ws4, [12, 9, 9, 12, 14, 40])
wrap_all(ws4, ws4.max_row - len(STAGES) + 1)

ws5 = wb.create_sheet('复核与未识别清单')
write_title(ws5, '棉朵BloomBaby · 复核与未识别清单（MB-04/07/08）', 7)
ws5.append([])
hdr = ['客户ID', '档案阶段', '行为推断阶段', '最终阶段', '标记', '复核原因', '复核动作建议']
ws5.append(hdr); style_header(ws5, ws5.max_row, len(hdr))
ACT = {'阶段冲突': '客服外呼核实二胎/信息过期，核实后更新档案',
       '预产期推算': '推送出生信息回填卡片，确认实际分娩日期',
       '建档补全': '发放宝宝信息建档问卷+通用券引导，两周后重判'}
for c in CUST:
    if c['review']:
        reason = '、'.join(c['flags']) or '无档案信号不足'
        if '阶段冲突' in c['flags']:
            act = ACT['阶段冲突']
        elif '预产期推算' in c['flags']:
            act = ACT['预产期推算']
        else:
            act = ACT['建档补全']
        ws5.append([c['cid'], c['pstage'] or '—', c['sig_stage'] or '—', c['final'],
                    '、'.join(c['flags']) or '—', reason, act])
autowidth(ws5, [9, 10, 12, 10, 16, 30, 44])
wrap_all(ws5, 3)

ws6 = wb.create_sheet('口径说明')
write_title(ws6, '棉朵BloomBaby · 识别报告 · 口径说明', 2)
ws6.append([])
ws6.append(['说明项', '内容']); style_header(ws6, 1, 2)
for a, b in [
    ('判定基准日', '2026-01-09（年货节启动前一日）；上季快照基准日2025-10-09'),
    ('判定优先级', '档案P0→行为信号P1→未识别（MB-01）；冲突阶段序号差≥2入复核队列，阶段以档案为准'),
    ('阶段口径', '孕期按距预产期天数（0~84孕晚/85~280孕早中）；婴幼按出生后天数（183/365/1096/2191分档，MB-02/03）'),
    ('推断口径', '行为信号强度：强3/中2/弱1，阶段得分≥4分采纳（MB-06/07）'),
    ('分布口径', '阶段占比分母=客户总数80；判定依据=档案%d/行为推断%d/未识别%d' % (n_profile, n_inferred, n_unident)),
    ('阈值判定', '未识别率%s→%s；复核标记率%s→%s；整体适配命中率%s→%s（MB-10）'
                 % (f'{unident_pct}%', t1, f'{review_pct}%', t2, f'{overall_rate}%', t3)),
    ('数据来源', '附件01~05，全部数字可复算；订单USD口径'),
]:
    ws6.append([a, b])
autowidth(ws6, [14, 110]); wrap_all(ws6, 2)
wb.save(os.path.join(DEL, '2026年货节母婴客户阶段识别与品类适配报告.xlsx'))
print('deliverable done')

# ============ stats.json（关键数字自洽证据） ============
stats = dict(
    base_date=str(BASE), snap_date=str(SNAP), N=N,
    dist=dict(dist), snap=dict(snap),
    pct={s: round(dist[s] / N * 100, 1) for s in STAGES},
    n_profile=n_profile, n_inferred=n_inferred, n_unident=n_unident,
    n_multi=n_multi, multi= MULTI, n_est=n_est, edd_est=EDD_EST,
    n_conflict=n_conflict, conflict=CONFLICT,
    n_review=n_review, review_pct=review_pct, unident_pct=unident_pct,
    inferred={c['cid']: c['final'] for c in CUST if not c['pstage'] and c['final'] != '未识别'},
    unident=[c['cid'] for c in CUST if c['final'] == '未识别'],
    orders_n=len(ORDERS), signals_n=len(SIGNALS),
    hit=hit, overall_rate=overall_rate,
    thresholds=dict(t1=t1, t2=t2, t3=t3),
    boundary={c['cid']: c['pbasis'] for c in CUST
              if c['cid'] in ('CU-019', 'CU-031', 'CU-041', 'CU-044', 'CU-062', 'CU-064', 'CU-072', 'CU-073')},
    conflict_detail={c['cid']: dict(pstage=c['pstage'], sig=c['sig_stage'], final=c['final'])
                     for c in CUST if c['cid'] in CONFLICT},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
