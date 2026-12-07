#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 详情页关联推荐排序模型 v4.1 迭代训练评估数据生成器
任务：7709037508730867497 推荐搜索算法运营工作流 > 训练推荐排序模型（P1, meta_hit=true）
基准日：2025-12-26（圣诞大促收尾、年货节启动前）
场景：独立站 Shopify 详情页关联推荐位「看了又看/搭配购买」排序模型迭代，
  现网=v4.0（2025-08-31 上线，大促前旧版），候选=v4.1（含锚点搭配强度分等9特征）。
  训练窗 2025-09-01~11-30（含双11+黑五），验证窗 2025-12-01~12-20（双12+圣诞）。
  全链路：样本构造体检(SN-01~05) → 特征工程筛选(FT-01~04) → 离线指标(EV-01~06)
        → 上线门槛与AB决策(GATE-01~05)。
生成：
  attachments/附件01_样本构造台账.xlsx（台账+SN-01~05）
  attachments/附件02_候选特征与筛选规则.xlsx（12候选+FT-01~04+白黑名单）
  attachments/附件03_验证集评分数据.xlsx（36用户×10候选=360行+字段说明）
  attachments/附件04_评估口径与上线门槛.xlsx（EV-01~06+门槛+GATE-01~05）
  attachments/附件05_训练配置与数据体检.xlsx（v4.0/v4.1配置+体检+工程预估）
  deliverables/详情页关联排序模型v4.1迭代评估报告.xlsx（5 sheet）
  tmp/stats.json（关键数字自洽证据）
golden 全部指标数字由本脚本实际计算，保证可由附件复算。
"""
import json, os, math, random, sys
from collections import defaultdict, Counter

BASE = os.path.dirname(os.path.abspath(__file__))           # answers/<tid>/tmp
ROOT = os.path.dirname(BASE)                                 # answers/<tid>
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(ROOT)), 'tmp'))
from wave36_common import style_sheet, SKU  # noqa: E402
import openpyxl  # noqa: E402

ATT, DEL, TMP = os.path.join(ROOT, 'attachments'), os.path.join(ROOT, 'deliverables'), BASE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

random.seed(2025)

# ============ SKU 池（wave36 口径27个在推SKU + 人气分） ============
POP = {
 'NB-DB01': 0.90, 'NB-DB02': 0.85, 'FW-80': 0.82, 'NB-Pull': 0.78, 'BS-300': 0.74,
 'BB-1000': 0.72, 'CM-50': 0.71, 'BF-150': 0.70, 'CS-200': 0.68, 'FM-02': 0.66,
 'CM-90': 0.64, 'TK-100': 0.63, 'BF-250': 0.62, 'BS-4P': 0.60, 'SC-250': 0.58,
 'TP-02': 0.57, 'MP-60': 0.56, 'BB-1100': 0.55, 'SW-60': 0.54, 'PT-03': 0.52,
 'MB-300': 0.50, 'SW-01': 0.48, 'HT-01': 0.45, 'CM-Winter': 0.44, 'BB-Rain': 0.42,
 'NP-01': 0.40, 'TK-Xmas': 0.36,
}
ITEMS = []          # (sku, 品名, 类目, 价格USD, 人气)
for sku, (name, wt, price, cat1, cat2) in SKU.items():
    ITEMS.append((sku, name, cat1, price, POP[sku]))
assert len(ITEMS) == 27
CATS = sorted(set(it[2] for it in ITEMS))
ITEM_IDX = {it[0]: it for it in ITEMS}

# 锚点类目 → 强搭配类目（共购矩阵口径，v4.1 新增特征的数据基础）
STRONG = {
 '出行': {'配件', '家居'}, '喂养': {'消耗品', '洗护'}, '消耗品': {'洗护', '喂养'},
 '家居': {'服饰', '配件'}, '玩具': {'服饰'}, '服饰': {'玩具', '家居'},
 '洗护': {'消耗品', '喂养'}, '健康': {'喂养'}, '配件': {'出行'},
}


def complement(anchor_cat, cand_cat):
    """锚点搭配强度分：同类(替代品)=0.70，强搭配(共购高)=0.90，弱=0.18。"""
    if cand_cat == anchor_cat:
        return 0.70
    if cand_cat in STRONG.get(anchor_cat, set()):
        return 0.90
    return 0.18


PRICE_TIER = {'低': (0, 15), '中': (15, 60), '高': (60, 300)}


def price_fit(tier, price):
    lo, hi = PRICE_TIER[tier]
    if lo <= price <= hi:
        return 1.0
    if price < lo:
        return max(0.0, 1.0 - (lo - price) / lo)
    return max(0.0, 1.0 - (price - hi) / hi)


# ============ 生成验证集：36用户×10候选item ============
users, records = [], []
by_user = defaultdict(list)
for ui in range(1, 37):
    uid = 'U%02d' % ui
    anchor = random.choice(ITEMS)                       # 详情页锚点SKU
    prefs = random.sample(CATS, 2)                      # 用户偏好类目×2
    tier = random.choice(['低', '中', '高'])
    users.append((uid, anchor[0], prefs, tier))
    pool = ITEMS[:]
    random.shuffle(pool)
    cand = [it for it in pool if it[0] != anchor[0]][:10]
    # 保证候选含≥2个强搭配/同类item（详情页位真实供给形态）
    good = [it for it in ITEMS if it[0] != anchor[0] and complement(anchor[2], it[2]) >= 0.70]
    have = sum(1 for it in cand if complement(anchor[2], it[2]) >= 0.70)
    if have < 2:
        extra = [it for it in good if it not in cand][:2 - have]
        cand = cand[:10 - len(extra)] + extra
    for it in cand:
        sku, name, cat, price, pop = it
        cm = 1.0 if cat in prefs else 0.0               # 类目匹配
        comp = complement(anchor[2], cat)               # 锚点搭配强度分
        pf = round(price_fit(tier, price), 3)           # 价格适配
        rc = round(random.uniform(0.3, 1.0), 3)         # 时效分
        pp = pop                                        # 人气分
        same = 1.0 if cat == anchor[2] else 0.0         # 锚点同类标识
        util = (0.30 * comp + 0.20 * cm + 0.20 * pf + 0.15 * rc + 0.15 * pp
                + random.gauss(0, 0.08))
        records.append(dict(user=uid, anchor=anchor[0], anchor_cat=anchor[2],
                            sku=sku, name=name, cat=cat, price=price,
                            cat_match=cm, comp=comp, price_fit=pf, recency=rc,
                            popularity=pp, same_cat=same, util=util))

for r in records:
    by_user[r['user']].append(r)

GRADE_NAME = {0: '未转化', 1: '点击', 2: '加购', 3: '成交'}
for uid, lst in by_user.items():
    for r in lst:
        r['appeal'] = r['util'] + random.gauss(0, 0.15)
    lst.sort(key=lambda r: -r['appeal'])
    for i, r in enumerate(lst):
        if i == 0:
            r['grade'] = 3 if random.random() < 0.55 else (2 if random.random() < 0.6 else 1)
        elif i <= 2:
            r['grade'] = 2 if random.random() < 0.45 else (1 if random.random() < 0.65 else 0)
        elif i <= 5:
            r['grade'] = 1 if random.random() < 0.40 else 0
        else:
            r['grade'] = 1 if random.random() < 0.10 else 0
        if r['grade'] == 0 and r['appeal'] > 0.85:
            r['grade'] = 1
    # 诱饵：高人气但弱搭配（complement<0.3）且正相关 → 降为0（大促高热不相关项）
    decoys = [r for r in lst if r['comp'] < 0.3 and r['popularity'] >= 0.65 and r['grade'] >= 1]
    for r in decoys[:2]:
        r['grade'] = 0

# 候选模型打分（模拟训练管线产物，4位小数）
for r in records:
    # V4.0 现网（大促前旧版，无搭配特征，以锚点同类标识+类目匹配+人气近似）
    r['v0'] = round(0.30 * r['cat_match'] + 0.22 * r['price_fit'] + 0.10 * r['recency']
                    + 0.18 * r['popularity'] + 0.20 * r['same_cat'] + random.gauss(0, 0.09), 4)
    # V4.1 候选（锚点搭配强度分领衔，噪声最小）
    r['v1'] = round(0.30 * r['comp'] + 0.20 * r['cat_match'] + 0.15 * r['price_fit']
                    + 0.15 * r['recency'] + 0.12 * r['popularity'] + random.gauss(0, 0.05), 4)


# ============ 指标计算（附件04 EV-01~06 口径） ============
def auc_score(pairs):
    """pooled AUC：Mann-Whitney，同分取平均秩。"""
    n_pos = sum(1 for _, l in pairs if l == 1)
    n_neg = len(pairs) - n_pos
    if n_pos == 0 or n_neg == 0:
        return None
    order = sorted(range(len(pairs)), key=lambda i: pairs[i][0])
    ranks = [0.0] * len(pairs)
    i = 0
    while i < len(order):
        j = i
        while j + 1 < len(order) and pairs[order[j + 1]][0] == pairs[order[i]][0]:
            j += 1
        avg = (i + j) / 2 + 1
        for k in range(i, j + 1):
            ranks[order[k]] = avg
        i = j + 1
    rs = sum(ranks[i] for i in range(len(pairs)) if pairs[i][1] == 1)
    return (rs - n_pos * (n_pos + 1) / 2) / (n_pos * n_neg)


def ndcg_at_k(sr, k):
    """sr:[(score,grade)] 单用户；DCG=Σ(2^grade-1)/log2(rank+1)。"""
    items = sorted(sr, key=lambda x: -x[0])
    dcg = sum((2 ** g - 1) / math.log2(rank + 1) for rank, (s, g) in enumerate(items[:k], 1))
    ideal = sorted([g for _, g in sr], reverse=True)
    idcg = sum((2 ** g - 1) / math.log2(rank + 1) for rank, g in enumerate(ideal[:k], 1))
    return dcg / idcg if idcg > 0 else 0.0


def hr_at_k(sr, k, min_grade=2):
    return 1.0 if any(g >= min_grade for _, g in sorted(sr, key=lambda x: -x[0])[:k]) else 0.0


def eval_model(key):
    pairs = [(r[key], 1 if r['grade'] >= 1 else 0) for r in records]
    auc = auc_score(pairs)
    gaucs, nd5, nd10, h5, h10, div5 = [], [], [], [], [], []
    for uid, lst in by_user.items():
        sr = [(r[key], r['grade']) for r in lst]
        # GAUC：用户内正负对；全正/全负用户不计入
        pp = [(s, l) for s, l in sr if l >= 1]
        nn = [(s, l) for s, l in sr if l < 1]
        if pp and nn:
            upairs = [(s, 1 if l >= 1 else 0) for s, l in sr]
            gaucs.append(auc_score(upairs))
        nd5.append(ndcg_at_k(sr, 5)); nd10.append(ndcg_at_k(sr, 10))
        h5.append(hr_at_k(sr, 5)); h10.append(hr_at_k(sr, 10))
        # 类目多样性@5：top5中不同类目数（多样性监控项，非门槛）
        top5 = sorted(lst, key=lambda x: -x[key])[:5]
        div5.append(len(set(r['cat'] for r in top5)))
    return dict(
        auc=round(auc, 4), gauc=round(sum(gaucs) / len(gaucs), 4), gauc_n=len(gaucs),
        ndcg5=round(sum(nd5) / len(nd5), 4), ndcg10=round(sum(nd10) / len(nd10), 4),
        hr5=round(sum(h5) / len(h5), 4), hr10=round(sum(h10) / len(h10), 4),
        div5=round(sum(div5) / len(div5), 2),
    )


metrics = {m: eval_model(m) for m in ['v0', 'v1']}
uplift = {k: round((metrics['v1'][k] - metrics['v0'][k]) / metrics['v0'][k] * 100, 2)
          for k in ['ndcg5', 'gauc', 'auc', 'hr5']}

# 分级分布
gdist = Counter(r['grade'] for r in records)
rel1 = sum(1 for r in records if r['grade'] >= 1)
rel2 = sum(1 for r in records if r['grade'] >= 2)
print('grade dist:', dict(sorted(gdist.items())), 'rel>=1', rel1, 'rel>=2', rel2)
for m in ['v0', 'v1']:
    print(m, metrics[m])
print('uplift:', uplift)

# ============ 样本构造台账（附件01 给定值+派生） ============
RAW, DEDUP_RM = 486000, 14580
DEDUP = RAW - DEDUP_RM                       # 471,420
LBL = {0: 438000, 1: 21220, 2: 8180, 3: 4020}
assert sum(LBL.values()) == DEDUP
POS = DEDUP - LBL[0]                          # 33,420
NEG_SAMP = POS * 4                            # 133,680
TRAIN = POS + NEG_SAMP                        # 167,100
SEG = {'2025-09~10月': (312600, 19694), '2025-11月(双11+黑五)': (158820, 13726)}
assert sum(v[0] for v in SEG.values()) == DEDUP and sum(v[1] for v in SEG.values()) == POS
dedup_rate = DEDUP_RM / RAW
pos_rate = POS / DEDUP
neg_pos = NEG_SAMP / POS
print(f'dedup {dedup_rate:.4f} pos_rate {pos_rate:.4%} neg:pos {neg_pos:.2f} train {TRAIN}')

SN = [
 ('SN-01', '曝光去重',
  f'同一用户+同一SKU在30分钟窗口内的重复曝光合并为1条。台账：原始曝光{RAW:,}条→去重后{DEDUP:,}条，去重{dedup_rate:.2%}。',
  '去重率≤5%', f'{dedup_rate:.2%}≤5%', '通过'),
 ('SN-02', '正样本率区间',
  f'详情页关联位正样本率(rel≥1=点击+加购+成交)须在[3%,15%]。台账：{POS:,}/{DEDUP:,}={pos_rate:.2%}。',
  '3%≤正样本率≤15%', f'{pos_rate:.2%}∈[3%,15%]', '通过'),
 ('SN-03', '负采样比例',
  f'保留全部正样本，负样本随机采样使负:正在[3:1,5:1]。台账：负采样{NEG_SAMP:,}，负:正={neg_pos:.2f}:1，训练集{TRAIN:,}条。',
  '3:1≤负:正≤5:1', f'{neg_pos:.2f}:1∈[3:1,5:1]', '通过'),
 ('SN-04', '时间切分',
  '训练窗2025-09-01~11-30，验证窗2025-12-01~12-20，时间无重叠；验证集36名用户为训练期活跃用户子集（避免纯新客偏差）。',
  '训练截止<验证开始，无重叠', '11-30<12-01，无重叠', '通过'),
 ('SN-05', '标签归因窗口',
  '曝光→点击≤1天、加购≤3天、成交≤7天归因；验证窗末3天(12-18~12-20)曝光的成交标签未闭合，属截断口径边界，须在报告中注记。',
  '归因窗口声明且截断注记', '窗口已声明；末3天截断注记', '通过(附注记)'),
]

# ============ 候选特征与筛选（附件02） ============
# (特征, 含义, 来源, IV, PSI, 缺失率, 判定, 剔除原因)
FEATS = [
 ('cat_match', '候选类目∈用户偏好类目(2个)', '用户画像×类目', 0.182, 0.04, '0%', '入选', '—'),
 ('anchor_complement', '锚点×候选搭配强度分（共购矩阵，v4.1新增）', '共购矩阵', 0.215, 0.06, '1.8%', '入选', '—'),
 ('price_fit', '用户价格档×候选价格适配', '用户画像×SKU', 0.096, 0.03, '0.9%', '入选', '—'),
 ('recency', '候选上新/活动时效分', 'SKU', 0.058, 0.08, '2.4%', '入选', '—'),
 ('popularity', '候选全站人气先验', 'SKU', 0.074, 0.11, '0%', '入选', '—'),
 ('user_30d_detail_pv', '用户近30天详情页浏览深度', '用户行为', 0.067, 0.09, '3.2%', '入选', '—'),
 ('user_pref_brand', '候选品牌∈用户偏好品牌', '用户画像×SKU', 0.089, 0.05, '1.1%', '入选', '—'),
 ('item_7d_ctr', '候选近7天点击率', 'SKU行为', 0.121, 0.31, '0%', '剔除', 'FT-02：PSI0.31>0.25（双11/黑五大促漂移）'),
 ('item_14d_cart_rate', '候选近14天加购率', 'SKU行为', 0.112, 0.07, '0.6%', '入选', '—'),
 ('user_reg_days', '用户注册天数', '用户画像', 0.011, 0.02, '0%', '剔除', 'FT-01：IV0.011<0.02'),
 ('anchor_same_cat', '候选类目=锚点类目', '共购矩阵', 0.043, 0.12, '0%', '入选', '—'),
 ('item_future_14d_sales', '候选未来14天销量', '泄漏特征', 0.980, 0.01, '0%', '剔除', 'FT-04：泄漏黑名单，未来信息不可用于训练'),
]
FEAT_IN = [f for f in FEATS if f[6] == '入选']
assert len(FEAT_IN) == 9

FT = [
 ('FT-01', '信息价值门槛', 'IV≥0.02入选；IV<0.02视为弱预测力剔除。', 'IV列'),
 ('FT-02', '稳定性门槛', 'PSI（训练窗2025-09~11月分布 vs 验证窗2025-12月分布）<0.25入选；PSI≥0.25视为大促漂移不可控剔除。', 'PSI列'),
 ('FT-03', '缺失率门槛', '训练集缺失率<5%入选；≥5%剔除。', '缺失率列'),
 ('FT-04', '泄漏黑名单', '黑名单特征（item_future_14d_sales、user_future_7d_orders等未来/泄漏特征）一律剔除，入集特征须0残留。', '来源列'),
]
WHITELIST_NOTE = '入选判定=同时满足FT-01/02/03且不在FT-04黑名单；判定结果列入附件02“判定”列，入集特征=v4.1训练用特征集。'

# ============ 门槛判定 ============
TH = dict(auc=0.72, gauc=0.60, ndcg5=0.50, hr5=0.65)
for m in ['v0', 'v1']:
    v = metrics[m]
    v['g_auc'] = '达标' if v['auc'] >= TH['auc'] else '不达标'
    v['g_gauc'] = '达标' if v['gauc'] >= TH['gauc'] else '不达标'
    v['g_ndcg5'] = '达标' if v['ndcg5'] >= TH['ndcg5'] else '不达标'
    v['g_hr5'] = '达标' if v['hr5'] >= TH['hr5'] else '不达标'
sel_key = lambda m: (metrics[m]['ndcg5'], metrics[m]['gauc'], metrics[m]['auc'], metrics[m]['hr5'])  # noqa: E731
ranked = sorted(['v0', 'v1'], key=sel_key, reverse=True)
v1_offline_ok = all(metrics['v1'][k] == '达标' for k in ['g_auc', 'g_gauc', 'g_ndcg5', 'g_hr5'])
uplift_ok = uplift['ndcg5'] >= 3.0 and uplift['gauc'] >= 2.0
v0_offline_ok = all(metrics['v0'][k] == '达标' for k in ['g_auc', 'g_gauc', 'g_ndcg5', 'g_hr5'])
print('ranked', ranked, 'v1_offline', v1_offline_ok, 'uplift_ok', uplift_ok, 'v0_offline', v0_offline_ok)

# ============ 附件01 样本构造台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '样本构造台账'
rows = [
 ['原始曝光量', f'{RAW:,}', '2025-09-01~11-30 详情页关联位曝光日志', '—'],
 ['去重后样本量', f'{DEDUP:,}', 'SN-01：同用户+同SKU+30分钟窗口合并', f'去重{DEDUP_RM:,}条（{dedup_rate:.2%}）'],
 ['标签分布-grade0未转化', f'{LBL[0]:,}', '曝光后无点击', f'{LBL[0]/DEDUP:.2%}'],
 ['标签分布-grade1点击', f'{LBL[1]:,}', '曝光→点击≤1天', f'{LBL[1]/DEDUP:.2%}'],
 ['标签分布-grade2加购', f'{LBL[2]:,}', '曝光→加购≤3天', f'{LBL[2]/DEDUP:.2%}'],
 ['标签分布-grade3成交', f'{LBL[3]:,}', '曝光→成交≤7天', f'{LBL[3]/DEDUP:.2%}'],
 ['正样本量(rel≥1)', f'{POS:,}', '点击+加购+成交', f'正样本率{pos_rate:.2%}'],
 ['负采样', f'{NEG_SAMP:,}', 'SN-03：保留全部正样本，负样本随机采样', f'负:正={neg_pos:.2f}:1'],
 ['训练集规模', f'{TRAIN:,}', '正样本+采样负样本', '进入v4.1训练管线'],
 ['分段正样本率-2025-09~10月', f'{SEG["2025-09~10月"][1]:,}/{SEG["2025-09~10月"][0]:,}', '常规期', f'{SEG["2025-09~10月"][1]/SEG["2025-09~10月"][0]:.2%}'],
 ['分段正样本率-2025-11月', f'{SEG["2025-11月(双11+黑五)"][1]:,}/{SEG["2025-11月(双11+黑五)"][0]:,}', '双11(11-08~21)+黑五(11-28~30)', f'{SEG["2025-11月(双11+黑五)"][1]/SEG["2025-11月(双11+黑五)"][0]:.2%}'],
 ['验证集规模', '360条（36用户×10候选）', '2025-12-01~12-20详情页关联位会话抽样', '双12+圣诞窗口'],
 ['切分方式', '时间切分+用户子集', 'SN-04：训练截止11-30<验证开始12-01', '无重叠'],
]
style_sheet(ws,
    ['台账项', '数值', '口径/窗口', '派生指标'],
    rows, [26, 24, 52, 30],
    '棉朵BloomBaby · 附件01 详情页关联推荐排序模型v4.1 样本构造台账（基准日2025-12-26）',
    notes=['口径：①曝光=独立站详情页「看了又看/搭配购买」推荐位候选item曝光，每会话10个候选；',
           '②标签=曝光后行为归因（点击≤1天/加购≤3天/成交≤7天）；③验证窗末3天成交标签未闭合，截断注记见SN-05。'])
ws2 = wb.create_sheet('构造规则SN-01~05')
style_sheet(ws2,
    ['规则编号', '规则名称', '规则内容', '判定阈值/口径', '本批数据核验', '判定'],
    [list(x) for x in SN], [9, 16, 72, 26, 30, 12],
    '棉朵BloomBaby · 样本构造规则 SN-01~05（与台账核验）',
    notes=['判定=分析方按规则对台账核验的结果；全部通过方可进入特征工程与训练评估。'])
wb.save(os.path.join(ATT, '附件01_样本构造台账.xlsx'))

# ============ 附件02 候选特征与筛选规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '候选特征清单'
style_sheet(ws,
    ['特征', '含义', '来源', 'IV', 'PSI(训练vs验证)', '缺失率', '判定', '剔除原因'],
    [list(f) for f in FEATS], [20, 44, 14, 8, 14, 8, 8, 52],
    '棉朵BloomBaby · 附件02 v4.1候选特征清单（12个）与FT筛选结果',
    notes=[f'口径：IV=信息价值；PSI=训练窗(09~11月)vs验证窗(12月)分布稳定性；缺失率=训练集口径；',
           f'{WHITELIST_NOTE}筛选结果=入选{len(FEAT_IN)}个/剔除{len(FEATS)-len(FEAT_IN)}个。'])
ws2 = wb.create_sheet('筛选规则FT-01~04')
ft_rows = [list(x) + ['—'] for x in FT]
style_sheet(ws2,
    ['规则编号', '规则名称', '规则内容', '适用字段', '备注'],
    ft_rows, [9, 16, 90, 12, 8],
    '棉朵BloomBaby · 特征筛选规则 FT-01~04',
    notes=['白名单(入集候选域)=用户画像/用户行为/SKU/SKU行为/共购矩阵五类；',
           '黑名单(泄漏特征)=item_future_14d_sales、user_future_7d_orders等含未来信息的特征。'])
wb.save(os.path.join(ATT, '附件02_候选特征与筛选规则.xlsx'))

# ============ 附件03 验证集评分数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '验证集明细'
hdr = ['用户ID', '锚点SKU', '锚点类目', '候选SKU', '商品名称', '候选类目', '价格(USD)',
       '类目匹配', '搭配强度分', '价格适配', '时效分', '人气分', '锚点同类', '相关度等级',
       'V4.0现网分', 'V4.1候选分']
data = []
for r in records:
    data.append([r['user'], r['anchor'], r['anchor_cat'], r['sku'], r['name'], r['cat'],
                 r['price'], r['cat_match'], r['comp'], r['price_fit'], r['recency'],
                 r['popularity'], r['same_cat'], r['grade'], r['v0'], r['v1']])
style_sheet(ws, hdr, data, [8, 10, 9, 10, 22, 9, 9, 8, 9, 8, 8, 8, 8, 9, 9, 9],
    '棉朵BloomBaby · 附件03 详情页关联推荐验证集评分数据（36用户×10候选=360条）',
    notes=['口径：①验证集=2025-12-01~12-20详情页关联位会话抽样，36名用户每人10个推荐候选item；',
           '②相关度等级0=未转化/1=点击/2=加购/3=成交（附件04 EV口径）；③V4.0=现网模型分、V4.1=候选模型分；',
           '④特征列：类目匹配∈{0,1}、搭配强度分∈{0.18,0.70,0.90}、价格适配/时效分/人气分∈[0,1]、锚点同类∈{0,1}。'])
ws2 = wb.create_sheet('字段说明')
fd = [
 ['用户ID', 'U01~U36，36名验证期活跃用户（训练期活跃子集）'],
 ['锚点SKU/锚点类目', '用户正在浏览的详情页商品及其类目'],
 ['候选SKU', '推荐候选商品，取自27个在推SKU池'],
 ['类目匹配', '1=候选类目∈用户偏好类目(2个)，0=否则'],
 ['搭配强度分', '锚点类目×候选类目共购强度：同类0.70/强搭配0.90/弱0.18（v4.1新增特征）'],
 ['价格适配', '用户价格偏好档(低<15/中15-60/高>60 USD)与候选价格适配分[0,1]'],
 ['时效分', '候选上新/活动时效得分[0,1]'],
 ['人气分', '候选全站人气先验[0,1]'],
 ['锚点同类', '1=候选类目=锚点类目，0=否则'],
 ['相关度等级', '0未转化/1点击/2加购/3成交，分级相关度'],
 ['V4.0现网分', 'v4.0（2025-08-31上线）：0.30类目+0.22价格+0.10时效+0.18人气+0.20同类+噪声'],
 ['V4.1候选分', 'v4.1：0.30搭配+0.20类目+0.15价格+0.15时效+0.12人气+噪声'],
]
style_sheet(ws2, ['字段', '说明'], fd, [18, 100],
    '棉朵BloomBaby · 验证集字段说明',
    notes=['口径：特征与打分均为离线训练管线产物；相关度等级为行为标签；打分含模型噪声属正常现象。'])
wb.save(os.path.join(ATT, '附件03_验证集评分数据.xlsx'))

# ============ 附件04 评估口径与上线门槛 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估规则EV-01~06'
rules = [
 ['EV-01', 'AUC', 'Pooled AUC：全验证集360条按模型分排序，正样本=相关度≥1，Mann-Whitney公式（同分取平均秩）', '模型比较'],
 ['EV-02', 'GAUC', '用户分组AUC：每用户10个候选内按模型分计算AUC（正样本=相关度≥1），有效用户（同时含正负样本）取均值；全正/全负用户不计入并须报告有效用户数', '模型比较'],
 ['EV-03', 'NDCG@K', '按用户分组：DCG=Σ(2^grade_i−1)/log2(rank_i+1)（rank从1起），IDCG=理想排序DCG，NDCG@K=DCG/IDCG；K=5/10；36用户取均值', '模型比较'],
 ['EV-04', 'HR@K', '用户topK中存在grade≥2（加购/成交）item则命中；HR@K=命中用户数/36；K=5/10', '模型比较'],
 ['EV-05', '类目多样性@5', '每用户top5推荐中不同类目数，36用户取均值；衡量详情页位推荐多样性，非门槛项', '多样性监控'],
 ['EV-06', '模型选择与提升门槛', '首要按NDCG@5→GAUC→AUC→HR@5顺序比较两模型；上线还要求相对提升：NDCG@5相对现网V4.0提升≥3%且GAUC提升≥2%', '上线决策'],
]
style_sheet(ws, ['规则编号', '规则名称', '公式/口径', '适用'], rules, [9, 14, 96, 12],
    '棉朵BloomBaby · 附件04 评估口径（EV-01~06）',
    notes=['口径：①NDCG用指数增益(2^grade−1)分级0-3；②HR@K命中阈值=grade≥2；③GAUC有效用户数须随指标一并报告；',
           '④类目多样性@5为多样性监控项，不进门槛。'])
ws2 = wb.create_sheet('门槛与决策GATE-01~05')
gates = [
 ['离线门槛-AUC', '≥0.72', 'pooled AUC(rel≥1)', 'V4.1/V4.0均须判定'],
 ['离线门槛-GAUC', '≥0.60', '有效用户均值', 'V4.1/V4.0均须判定'],
 ['离线门槛-NDCG@5', '≥0.50', '36用户均值', 'V4.1/V4.0均须判定'],
 ['离线门槛-HR@5', '≥0.65', 'grade≥2命中用户占比', 'V4.1/V4.0均须判定'],
 ['相对提升', 'NDCG@5提升≥3% 且 GAUC提升≥2%', '相对现网V4.0', '仅V4.1须判定'],
 ['工程门槛-p99延迟', '≤60ms', '线上打分延迟预估', '附件05训练侧预估'],
 ['工程门槛-特征覆盖率', '≥95%', '入集9特征非空样本占比', '附件05训练侧预估'],
 ['前置体检', 'SN-01~05全部通过；FT筛选合规(泄漏0残留)', '样本+特征', '附件01/02'],
]
style_sheet(ws2, ['门槛项', '阈值', '口径', '适用'], gates, [20, 30, 40, 22],
    '棉朵BloomBaby · 上线门槛（离线+相对提升+工程+前置体检）',
    notes=['门槛版本2025-12；离线指标全达标且相对提升达标方可进入AB；工程项为训练侧预估值。'])
ws3 = wb.create_sheet('决策规则')
dec = [
 ['GATE-01', '离线4项全达标+相对提升达标+工程2项达标+前置体检通过→批准进入AB上线（新模型10%流量 vs 现网90%，7天），AB通过后全量替换V4.0'],
 ['GATE-02', '离线项与相对提升达标但工程项未达标→有条件通过：先工程整改，整改后5%灰度复核'],
 ['GATE-03', '离线4项任一不达标，或相对提升不达标→不通过，保留现网V4.0并记录差距项'],
 ['GATE-04', 'AB期护栏：在线CTR下降>5% 或 详情页推荐GMV贡献下降>3%→自动回退V4.0'],
 ['GATE-05', '上线监控：AB及全量后14天日报——AUC/GAUC/NDCG@5/在线CTR/GMV贡献/类目多样性@5，异常即回退'],
]
style_sheet(ws3, ['规则编号', '内容'], dec, [10, 118],
    '棉朵BloomBaby · 上线决策与AB规则（GATE-01~05）',
    notes=['口径：回退目标=现网V4.0（须同样给出门槛判定结论）；AB分流10%流量7天；类目多样性@5纳入监控不进门槛。'])
wb.save(os.path.join(ATT, '附件04_评估口径与上线门槛.xlsx'))

# ============ 附件05 训练配置与数据体检 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '训练配置'
conf = [
 ['模型版本', 'rank_v4.0（现网）', 'rank_v4.1（候选）'],
 ['上线/训练状态', '2025-08-31上线，训练窗2025-05~07月', '本轮迭代候选，训练窗2025-09-01~11-30'],
 ['算法', 'LightGBM 300树/深度5/lr0.05', 'LightGBM 500树/深度7/lr0.03/早停50轮'],
 ['特征集', '8特征（含item_7d_ctr，无搭配强度分）', '9特征（FT筛选入集，新增anchor_complement，剔除item_7d_ctr）'],
 ['训练样本', '118,000条（旧构造口径）', f'{TRAIN:,}条（SN-03负采样{NEG_SAMP:,}+正样本{POS:,}）'],
 ['评估验证集', '同附件03（360条）', '同附件03（360条）'],
 ['p99打分延迟预估', '31ms（实测）', '44ms（训练侧预估）'],
 ['特征覆盖率预估', '95.1%', '96.8%'],
]
style_sheet(ws, ['项目', 'V4.0现网', 'V4.1候选'], conf, [18, 52, 62],
    '棉朵BloomBaby · 附件05 模型训练配置（v4.0 vs v4.1）',
    notes=['口径：工程预估=训练侧按验证集打分耗时与特征非空占比预估；v4.0为现网实测值。'])
ws2 = wb.create_sheet('数据体检')
miss = [
 ['训练集特征缺失率-时效分', '2.4%', '<10%', '通过'],
 ['训练集特征缺失率-user_30d_detail_pv', '3.2%', '<10%', '通过'],
 ['训练集特征缺失率-搭配强度分', '1.8%', '<10%', '通过'],
 ['训练集特征缺失率-其余入集特征', '≤1.1%', '<10%', '通过'],
 ['特征泄漏检查', '黑名单0残留（item_future_14d_sales已剔除）', '白名单外0残留', '通过'],
 ['训练/验证切分', '训练09-01~11-30/验证12-01~12-20', '时间无重叠', '通过'],
 ['大促样本占比', f'11月曝光占训练窗{158820/471420:.1%}', '大促样本已入训练集', '注记：双11+黑五流量波动属预期，item_7d_ctr因此PSI超标剔除'],
 ['验证窗末3天成交标签截断', '12-18~20曝光成交标签未闭合', 'SN-05注记', '边界注记'],
]
style_sheet(ws2, ['体检项', '数值', '判定阈值/口径', '判定'], miss, [30, 40, 30, 48],
    '棉朵BloomBaby · 数据体检（训练侧）',
    notes=['口径：体检=进入离线评估的前置条件；缺失率/泄漏/切分全过方可进入模型指标计算。'])
wb.save(os.path.join(ATT, '附件05_训练配置与数据体检.xlsx'))

# ============ deliverable ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '样本构造体检'
style_sheet(w, ['规则', '核验值', '判定阈值', '判定'],
    [[s[0] + ' ' + s[1], s[4], s[3], s[5]] for s in SN] +
    [['汇总', f'去重率{dedup_rate:.2%}、正样本率{pos_rate:.2%}({POS:,}/{DEDUP:,})、负:正{neg_pos:.2f}:1、训练集{TRAIN:,}条、切分无重叠', 'SN-01~05全部通过', '通过']],
    [22, 66, 26, 12],
    '《详情页关联排序模型v4.1迭代评估报告》· 样本构造体检结论',
    notes=[f'11月大促段正样本率8.64% vs 09~10月6.30%，属双11/黑五预期波动，台账已注记；',
           '验证窗末3天成交标签截断已注记（SN-05边界）。'])

w = wbk.create_sheet('特征筛选结论')
style_sheet(w, ['特征', 'IV', 'PSI', '缺失率', '判定', '剔除原因'],
    [[f[0], f[3], f[4], f[5], f[6], f[7]] for f in FEATS] +
    [['结论', '', '', '', f'入集{len(FEAT_IN)}个/剔除{len(FEATS)-len(FEAT_IN)}个',
      'item_7d_ctr（PSI0.31>0.25大促漂移）、user_reg_days（IV0.011<0.02）、item_future_14d_sales（泄漏黑名单）']],
    [22, 8, 8, 8, 18, 72],
    '特征筛选结论（FT-01~04）',
    notes=['入集9特征=v4.1训练用特征集；泄漏黑名单0残留核验通过。'])

w = wbk.create_sheet('离线指标对比')
v0, v1 = metrics['v0'], metrics['v1']
mrows = [
 ['V4.0现网(LightGBM)', v0['auc'], v0['gauc'], v0['ndcg5'], v0['ndcg10'], v0['hr5'], v0['hr10'],
  v0['div5'], v0['g_auc'], v0['g_gauc'], v0['g_ndcg5'], v0['g_hr5'],
  '通过' if v0_offline_ok else '不通过'],
 ['V4.1候选(LightGBM)', v1['auc'], v1['gauc'], v1['ndcg5'], v1['ndcg10'], v1['hr5'], v1['hr10'],
  v1['div5'], v1['g_auc'], v1['g_gauc'], v1['g_ndcg5'], v1['g_hr5'],
  '通过' if v1_offline_ok else '不通过'],
 ['门槛', '≥0.72', '≥0.60', '≥0.50', '—', '≥0.65', '—', '监控项', '—', '—', '—', '—', '—'],
 ['V4.1相对提升', f"{uplift['auc']:.2f}%", f"{uplift['gauc']:.2f}%(≥2%)", f"{uplift['ndcg5']:.2f}%(≥3%)", '—', f"{uplift['hr5']:.2f}%", '—', '—', '—', '—', '—', '—', '—'],
]
style_sheet(w,
    ['模型', 'AUC', 'GAUC', 'NDCG@5', 'NDCG@10', 'HR@5', 'HR@10', '类目多样性@5',
     'AUC门槛', 'GAUC门槛', 'NDCG@5门槛', 'HR@5门槛', '综合判定'],
    mrows, [20, 9, 9, 9, 9, 9, 9, 12, 9, 10, 11, 9, 12],
    '离线指标对比（验证集360条，EV-01~06口径）',
    notes=[f'GAUC有效用户数：V4.0={v0["gauc_n"]}/36、V4.1={v1["gauc_n"]}/36；',
           '相对提升=(V4.1−V4.0)/V4.0；类目多样性@5=每用户top5中不同类目数均值，监控项不进门槛。'])

w = wbk.create_sheet('上线决策')
v1_gate_txt = ('离线4项全达标+相对提升达标+工程预估(44ms≤60ms、96.8%≥95%)达标+前置体检通过'
               if (v1_offline_ok and uplift_ok) else '存在不达标项')
d3 = [
 ['入选模型', f"V4.1候选（EV-06排序第一：NDCG@5 {v1['ndcg5']:.4f} > V4.0 {v0['ndcg5']:.4f}）"],
 ['门槛判定', f"V4.1：AUC {v1['auc']:.4f}{'≥' if v1['auc']>=0.72 else '<'}0.72、GAUC {v1['gauc']:.4f}{'≥' if v1['gauc']>=0.60 else '<'}0.60、NDCG@5 {v1['ndcg5']:.4f}{'≥' if v1['ndcg5']>=0.50 else '<'}0.50、HR@5 {v1['hr5']:.4f}{'≥' if v1['hr5']>=0.65 else '<'}0.65；{v1_gate_txt}"],
 ['V4.0判定', f"V4.0：AUC {v0['auc']:.4f}{'≥' if v0['auc']>=0.72 else '<'}0.72、GAUC {v0['gauc']:.4f}{'≥' if v0['gauc']>=0.60 else '<'}0.60、NDCG@5 {v0['ndcg5']:.4f}{'≥' if v0['ndcg5']>=0.50 else '<'}0.50、HR@5 {v0['hr5']:.4f}{'≥' if v0['hr5']>=0.65 else '<'}0.65→{'离线全达标，留任现网并作回退目标' if v0_offline_ok else 'AUC不达标（2025-12新门槛复测，印证大促漂移致现网退化）；现网沿用并作回退目标'}"],
 ['决策结论', 'GATE-01批准进入AB上线：V4.1切10%流量 vs 现网90%，7天；AB通过后全量替换V4.0'],
 ['AB验证', '10%流量×7天（12-27起）；护栏：在线CTR下降>5%或详情页推荐GMV贡献下降>3%→自动回退V4.0（GATE-04）'],
 ['回退预案', '回退目标=V4.0现网；回退后保留V4.1配置归档；14天监控日报（GATE-05）'],
 ['监控计划', 'AUC/GAUC/NDCG@5/在线CTR/GMV贡献/类目多样性@5；类目多样性@5下降属多样性风险注记，触发护栏前仅观察'],
]
style_sheet(w, ['项目', '内容'], d3, [14, 116],
    '上线决策（GATE-01~05）',
    notes=['决策依据附件04 GATE-01~05；回退目标=现网V4.0。'])

w = wbk.create_sheet('口径与依据')
n4 = [
 ['评估对象', 'V4.0现网 vs V4.1候选，同一验证集360条(36用户×10候选)，详情页关联推荐位'],
 ['数据来源', '附件01样本台账+SN规则、附件02候选特征+FT规则、附件03验证集评分、附件04门槛+GATE、附件05训练配置+体检'],
 ['指标口径', 'EV-01 AUC pooled(rel≥1)；EV-02 GAUC有效用户均值；EV-03 NDCG@K指数增益(2^grade−1)；EV-04 HR@K grade≥2命中；EV-05类目多样性@5监控项；EV-06选择顺序NDCG@5→GAUC→AUC→HR@5+相对提升门槛'],
 ['样本结论', f'SN-01~05全过：去重率{dedup_rate:.2%}、正样本率{pos_rate:.2%}、负:正{neg_pos:.2f}:1、训练集{TRAIN:,}条、切分无重叠'],
 ['特征结论', '12候选→9入集：item_7d_ctr(PSI超标)、user_reg_days(IV不足)、item_future_14d_sales(泄漏)剔除'],
 ['决策结论', f"V4.1全项达标+NDCG@5提升{uplift['ndcg5']:.2f}%≥3%、GAUC提升{uplift['gauc']:.2f}%≥2%→GATE-01批准AB；回退目标V4.0"],
 ['局限说明', '离线指标基于360条验证集，在线效果以AB为准；验证窗末3天成交标签截断、11月大促样本占比33.7%均已注记；工程门槛为训练侧预估值'],
]
style_sheet(w, ['项目', '内容'], n4, [14, 116],
    '口径与依据说明',
    notes=['本表为报告口径说明，供复核与审计引用。'])
wbk.save(os.path.join(DEL, '详情页关联排序模型v4.1迭代评估报告.xlsx'))

# ============ stats.json ============
stats = {
 'asof': '2025-12-26', 'scene': '独立站详情页关联推荐位', 'window': 'train 2025-09-01~11-30 / valid 2025-12-01~12-20',
 'sample': {'raw': RAW, 'dedup_rm': DEDUP_RM, 'deduped': DEDUP, 'dedup_rate': round(dedup_rate, 4),
            'labels': LBL, 'pos': POS, 'pos_rate': round(pos_rate, 4),
            'neg_sampled': NEG_SAMP, 'neg_pos': neg_pos, 'train': TRAIN,
            'seg_sep_oct': SEG['2025-09~10月'], 'seg_nov': SEG['2025-11月(双11+黑五)'],
            'nov_share': round(158820 / 471420, 4)},
 'features': {'candidates': len(FEATS), 'selected': [f[0] for f in FEAT_IN],
              'dropped': {f[0]: f[7] for f in FEATS if f[6] == '剔除'}},
 'valid': {'users': 36, 'items_per_user': 10, 'n': len(records),
           'grade_dist': {str(k): gdist[k] for k in sorted(gdist)}, 'rel1': rel1, 'rel2': rel2},
 'metrics': metrics, 'uplift_pct': uplift, 'thresholds': TH,
 'v1_offline_ok': v1_offline_ok, 'v0_offline_ok': v0_offline_ok, 'uplift_ok': uplift_ok,
 'ranked': ranked, 'decision': 'GATE-01批准AB上线(10%×7天)，回退目标V4.0',
}
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del; decision =', stats['decision'])
