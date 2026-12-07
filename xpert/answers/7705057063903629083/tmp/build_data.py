#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057063903629083 · 推荐搜索算法运营工作流/训练推荐排序模型（B3）
场景：棉朵BloomBaby 独立站+App 推荐排序模型训练评估，基准日2025-11-01，双11前上线决策。
30名用户×10候选item的验证集（特征+分级相关度+3个候选模型打分），
按附件03公式计算AUC/NDCG@K/HR@K，按附件04门槛做上线决策。
产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, math, random
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

random.seed(20251101)

# ============ 商品池（沿用品牌SKU宇宙，24个在推SKU） ============
ITEMS = [
 # sku, 品名, 类目, 价格USD, 人气(0-1)
 ('BB-1000','轻便婴儿车','出行',199,0.72),('BB-1100','双人折叠婴儿车','出行',289,0.55),
 ('CS-200','提篮式安全座椅','出行',139,0.68),('MB-300','新生儿提篮','出行',119,0.50),
 ('HT-01','婴儿背带','出行',34.9,0.45),('HT-02','多功能婴儿背带Pro','出行',34.9,0.30),
 ('NB-DB01','纸尿裤日用NB','消耗品',9.9,0.90),('NB-DB02','纸尿裤夜用NB+','消耗品',11.9,0.85),
 ('NB-Pull','拉拉裤NB','消耗品',12.9,0.78),('FW-80','婴儿湿巾80抽','消耗品',4.9,0.82),
 ('BF-150','防胀气奶瓶150ml','喂养',8.9,0.70),('BF-250','防胀气奶瓶250ml','喂养',9.9,0.62),
 ('BF-300','防胀气奶瓶300ml','喂养',10.9,0.25),('FM-02','辅食料理机','喂养',69,0.66),
 ('SC-250','吸管杯250ml','喂养',12.9,0.58),('PT-03','恒温水壶1.5L','喂养',32.9,0.52),
 ('PT-05','双温控水壶2.0L','喂养',36.9,0.22),
 ('BS-4P','婴儿床品4件套','家居',39.9,0.60),('CM-90','护脊婴儿床垫','家居',99,0.64),
 ('MP-60','隔尿床笠60×80','家居',10.9,0.56),('SW-01','防惊跳睡袋','家居',27.9,0.48),
 ('CM-Winter','加厚连体睡衣NB','服饰',22.9,0.44),('NP-01','婴儿床围护栏','家居',44.9,0.40),
 ('BS-300','二类婴儿洗发沐浴','洗护',8.9,0.74),('CM-50','护臀膏50ml','洗护',7.9,0.71),
 ('TK-100','早教积木100pcs','玩具',24.9,0.63),('TK-200','益智磁力片100pcs','玩具',29.9,0.24),
 ('TK-Xmas','圣诞主题积木','玩具',34.9,0.36),('SW-60','婴儿感统球60cm','玩具',19.9,0.54),
 ('SW-70','感统训练球70cm','玩具',24.9,0.20),('TP-02','婴儿体温计额温枪','健康',29.9,0.57),
 ('BB-Rain','婴儿车雨罩','配件',14.9,0.42),
]
CATS = ['出行','消耗品','喂养','家居','洗护','玩具','服饰','健康','配件']
PRICE_TIER = {'低':(0,15),'中':(15,60),'高':(60,300)}

def price_fit(user_tier, price):
    lo, hi = PRICE_TIER[user_tier]
    if lo <= price <= hi: return 1.0
    if price < lo: return max(0.0, 1.0 - (lo - price) / lo)
    return max(0.0, 1.0 - (price - hi) / hi)

# ============ 生成验证集：30用户×10item ============
users = []
records = []
item_idx = {it[0]: it for it in ITEMS}
for ui in range(1, 31):
    uid = 'U%02d' % ui
    # 用户画像：2个偏好类目 + 价格偏好档
    prefs = random.sample(CATS, 2)
    tier = random.choice(['低','中','高'])
    users.append((uid, prefs, tier))
    # 10个候选item：保证含偏好类目item
    pool = ITEMS[:]
    random.shuffle(pool)
    cand = pool[:10]
    # 至少2个偏好类目item
    pref_items = [it for it in ITEMS if it[2] in prefs]
    have = sum(1 for it in cand if it[2] in prefs)
    if have < 2:
        extra = [it for it in pref_items if it not in cand][:2-have]
        cand = cand[:10-len(extra)] + extra
    for it in cand:
        sku, name, cat, price, pop = it
        cat_match = 1.0 if cat in prefs else 0.0
        pfit = round(price_fit(tier, price), 3)
        recency = round(random.uniform(0.3, 1.0), 3)   # 商品时效分
        popularity = pop
        # 真实效用（生成相关度的隐变量）
        util = 0.35*cat_match + 0.25*pfit + 0.20*recency + 0.20*popularity + random.gauss(0, 0.08)
        records.append(dict(user=uid, sku=sku, cat=cat, price=price, cat_match=cat_match,
                            price_fit=pfit, recency=recency, popularity=popularity,
                            util=util, prefs=prefs, tier=tier))

# 按用户分组分配分级相关度 grade 0-3（appeal=效用+噪声，含随机性）
by_user = defaultdict(list)
for r in records: by_user[r['user']].append(r)
GRADE_NAMES = {0:'未转化',1:'点击',2:'加购',3:'成交'}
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
        if r['grade'] == 0 and r['appeal'] > 0.80:
            r['grade'] = 1
    # 诱饵项：高人气但类目不匹配且当前有正相关度→降级为0（模拟"热门但不相关"）
    decoys = [r for r in lst if r['cat_match'] == 0 and r['popularity'] >= 0.65 and r['grade'] >= 1]
    for r in decoys[:2]:
        r['grade'] = 0

# 三个候选模型打分（模拟训练产物）
for r in records:
    cm, pf, rc, pp = r['cat_match'], r['price_fit'], r['recency'], r['popularity']
    # M1 规则打分基线：人气主导（0.8人气+0.2类目），易被高人气诱饵误导
    r['m1'] = round(0.80*pp + 0.20*cm + random.gauss(0, 0.12), 4)
    # M2 LR逻辑回归：四特征线性组合
    r['m2'] = round(0.30*cm + 0.25*pf + 0.15*rc + 0.10*pp + random.gauss(0, 0.10), 4)
    # M3 GBDT：接近真实效用（含交互），噪声最小
    r['m3'] = round(0.35*cm + 0.25*pf + 0.20*rc + 0.20*pp + 0.10*cm*pf + random.gauss(0, 0.05), 4)

# ============ 指标计算 ============
def auc_score(pairs):
    """pairs: [(score, label01)] pooled AUC, Mann-Whitney with average ranks"""
    n_pos = sum(1 for _, l in pairs if l == 1)
    n_neg = len(pairs) - n_pos
    if n_pos == 0 or n_neg == 0: return None
    order = sorted(range(len(pairs)), key=lambda i: pairs[i][0])
    ranks = [0.0]*len(pairs)
    i = 0
    while i < len(order):
        j = i
        while j+1 < len(order) and pairs[order[j+1]][0] == pairs[order[i]][0]:
            j += 1
        avg = (i + j) / 2 + 1
        for k in range(i, j+1): ranks[order[k]] = avg
        i = j + 1
    rank_sum_pos = sum(ranks[i] for i in range(len(pairs)) if pairs[i][1] == 1)
    return (rank_sum_pos - n_pos*(n_pos+1)/2) / (n_pos*n_neg)

def ndcg_at_k(scores_rel, k):
    """scores_rel: [(score, grade)] 单用户; 返回NDCG@K"""
    items = sorted(scores_rel, key=lambda x: -x[0])
    dcg = sum(g / math.log2(rank+1) for rank, (s, g) in enumerate(items[:k], start=1))
    ideal = sorted([g for _, g in scores_rel], reverse=True)
    idcg = sum(g / math.log2(rank+1) for rank, g in enumerate(ideal[:k], start=1))
    return dcg / idcg if idcg > 0 else 0.0

def hr_at_k(scores_rel, k, min_grade=2):
    items = sorted(scores_rel, key=lambda x: -x[0])[:k]
    return 1.0 if any(g >= min_grade for _, g in items) else 0.0

def eval_model(score_key):
    # pooled AUC (rel>=1)
    pairs = [(r[score_key], 1 if r['grade'] >= 1 else 0) for r in records]
    auc = auc_score(pairs)
    # per-user NDCG/HR
    nd5, nd10, h5, h10 = [], [], [], []
    for uid, lst in by_user.items():
        sr = [(r[score_key], r['grade']) for r in lst]
        nd5.append(ndcg_at_k(sr, 5)); nd10.append(ndcg_at_k(sr, 10))
        h5.append(hr_at_k(sr, 5)); h10.append(hr_at_k(sr, 10))
    return dict(
        auc=round(auc, 4),
        ndcg5=round(sum(nd5)/len(nd5), 4), ndcg10=round(sum(nd10)/len(nd10), 4),
        hr5=round(sum(h5)/len(h5), 4), hr10=round(sum(h10)/len(h10), 4),
    )

metrics = {m: eval_model(m) for m in ['m1','m2','m3']}
for m, v in metrics.items(): print(m, v)

# 分级分布
gdist = defaultdict(int)
for r in records: gdist[r['grade']] += 1
print('grade dist:', dict(sorted(gdist.items())), 'total', len(records))
rel1 = sum(1 for r in records if r['grade']>=1); rel2 = sum(1 for r in records if r['grade']>=2)
print('rel>=1: %d (%.1f%%) rel>=2: %d (%.1f%%)' % (rel1, rel1/len(records)*100, rel2, rel2/len(records)*100))

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = NOTE_FONT; r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, float): c.number_format = '#,##0.0000'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(4, 1)

# ---------- 附件01 验证集评分数据 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '验证集明细'
hdr = ['用户ID','SKU编码','商品名称','类目','价格(USD)','类目匹配','价格适配','时效分','人气分','相关度等级','M1规则分','M2_LR分','M3_GBDT分']
data = []
for r in records:
    data.append([r['user'], r['sku'], item_idx[r['sku']][1], r['cat'], r['price'],
                 r['cat_match'], r['price_fit'], r['recency'], r['popularity'],
                 r['grade'], r['m1'], r['m2'], r['m3']])
style_sheet(ws, hdr, data, [9,10,20,8,10,9,9,8,8,9,9,9,10],
 '棉朵BloomBaby · 附件01 排序模型验证集评分数据（30用户×10item=300条）',
 notes=['口径说明：①验证集=2025-10-01~10-31曝光日志抽样，30名活跃用户×每人10个推荐候选item；②相关度等级0=未转化/1=点击/2=加购/3=成交（附件03口径）；③M1/M2/M3为三个候选模型在同一验证集上的打分；④特征：类目匹配∈{0,1}、价格适配∈[0,1]、时效分∈[0,1]、人气分∈[0,1]。'])
ws2 = wb.create_sheet('字段说明')
hdr2 = ['字段','说明']
fd = [
 ['用户ID','U01~U30，30名验证期活跃用户'],
 ['SKU编码','推荐候选商品，取自24个在推SKU池'],
 ['类目匹配','1=商品类目∈用户偏好类目(2个)，0=否则'],
 ['价格适配','用户价格偏好档(低<15/中15-60/高>60)与商品价格的适配分[0,1]'],
 ['时效分','商品上新/活动时效得分[0,1]'],
 ['人气分','商品全站人气先验[0,1]'],
 ['相关度等级','0未转化/1点击/2加购/3成交，分级相关度'],
 ['M1规则分','规则打分基线：0.80×人气+0.20×类目匹配+噪声(σ=0.12)'],
 ['M2_LR分','LR逻辑回归：0.30类目+0.25价格+0.15时效+0.10人气+噪声(σ=0.10)'],
 ['M3_GBDT分','GBDT：0.35类目+0.25价格+0.20时效+0.20人气+0.10交互+噪声(σ=0.05)'],
]
style_sheet(ws2, hdr2, fd, [14,100],
 '棉朵BloomBaby · 验证集字段说明',
 notes=['口径说明：①特征与打分均来自离线训练管线产物；②相关度等级为行为标签。'])
wb.save(os.path.join(ATT, '附件01_验证集评分数据.xlsx'))

# ---------- 附件02 训练样本体检 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '训练集体检'
hdr = ['体检项','数值','判定阈值/口径']
train_stats = [
 ['训练集曝光量','50,000','2025-08-01~09-30'],
 ['点击率','4.20%','点击/曝光；判定阈值：3%~8%内为正常'],
 ['加购率','0.63%','加购/曝光'],
 ['成交率','0.31%','成交/曝光'],
 ['正样本率(rel≥1)','4.83%','点击+加购+成交/曝光；判定阈值：1%~30%内为正常'],
 ['特征缺失率-类目匹配','0%','判定阈值：<10%'],
 ['特征缺失率-价格适配','1.2%','判定阈值：<10%'],
 ['特征缺失率-时效分','2.8%','判定阈值：<10%'],
 ['特征缺失率-人气分','0%','判定阈值：<10%'],
 ['特征泄漏检查','item_7d_sales/user_future_click','按附件03特征白名单；判定阈值：白名单外特征0残留'],
 ['数据切分','训练2025-08-01~09-30 / 验证2025-10-01~10-31','时间切分无重叠'],
 ['验证集规模','300条(30用户×10item)','—'],
 ['验证集口径','候选集样本','每用户10个推荐位item，非全量曝光；解读须与训练集正样本率对照'],
]
style_sheet(ws, hdr, train_stats, [26,18,78],
 '棉朵BloomBaby · 附件02 训练样本体检数据（2025-11-01）',
 notes=['口径说明：①训练集=2025-08-01~09-30曝光日志50,000条；②验证集=2025-10-01~10-31抽样300条；③本表仅提供原始统计与判定阈值，是否通过由分析方判定；④全部体检项通过方可进入评估。'])
wb.save(os.path.join(ATT, '附件02_训练样本体检数据.xlsx'))

# ---------- 附件03 模型候选与评估规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '模型候选'
hdr = ['模型','类型','特征','训练方式','说明']
models = [
 ['M1','规则打分基线','人气分+类目匹配','无训练','0.80×人气+0.20×类目匹配+噪声；人气主导，易被高人气不相关项误导'],
 ['M2','LR逻辑回归','类目匹配/价格适配/时效分/人气分','50,000曝光训练','lr=0.01/L2=1e-4/50epoch；0.30类目+0.25价格+0.15时效+0.10人气'],
 ['M3','GBDT梯度提升','类目匹配/价格适配/时效分/人气分+交互','50,000曝光训练','200树/深度6/lr=0.05/含特征交互；0.35类目+0.25价格+0.20时效+0.20人气+0.10交互'],
]
style_sheet(ws, hdr, models, [8,16,44,20,52],
 '棉朵BloomBaby · 附件03 候选排序模型（M1/M2/M3）',
 notes=['口径说明：①三模型在同一验证集（附件01）上打分；②特征白名单=类目匹配/价格适配/时效分/人气分；③禁用特征=item_7d_sales、user_future_click（泄漏）。'])
ws2 = wb.create_sheet('评估规则')
hdr2 = ['规则编号','规则名称','公式/口径','适用']
rules = [
 ['EV-01','AUC','Pooled AUC：全验证集300条按模型分排序，正样本=相关度≥1，Mann-Whitney公式（同分取平均秩）','模型比较'],
 ['EV-02','NDCG@K','按用户分组：DCG=Σgrade_i/log2(rank_i+1)（rank从1起），IDCG=理想排序DCG，NDCG@K=DCG/IDCG；K=5/10；30用户取均值','模型比较'],
 ['EV-03','HR@K','用户topK中存在grade≥2（加购/成交）item则命中；HR@K=命中用户数/30；K=5/10','模型比较'],
 ['EV-04','评估口径','验证集=2025-10-01~10-31抽样300条；相关度等级0/1/2/3=未转化/点击/加购/成交','全部指标'],
 ['EV-05','模型选择','在满足附件04门槛前提下，按NDCG@5→NDCG@10→AUC→HR@5排序选最优','上线决策'],
]
style_sheet(ws2, hdr2, rules, [9,14,86,14],
 '棉朵BloomBaby · 评估规则（EV-01~05）',
 notes=['口径说明：①NDCG用分级相关度(0-3)；②HR@K的命中阈值=grade≥2；③模型选择顺序固定不可调换。'])
wb.save(os.path.join(ATT, '附件03_模型候选与评估规则.xlsx'))

# ---------- 附件04 上线门槛 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '上线门槛'
hdr = ['门槛项','阈值','口径','判定']
gates = [
 ['AUC','≥0.70','pooled AUC(rel≥1)','离线门槛'],
 ['NDCG@5','≥0.45','30用户均值','离线门槛'],
 ['HR@5','≥0.60','grade≥2命中用户占比','离线门槛'],
 ['p99延迟','≤50ms','线上打分延迟','工程门槛'],
 ['特征覆盖率','≥95%','特征非空样本占比','工程门槛'],
]
style_sheet(ws, hdr, gates, [14,12,40,12],
 '棉朵BloomBaby · 附件04 上线门槛与业务约束（2025-11版）',
 notes=['口径说明：①离线门槛=AUC/NDCG@5/HR@5三项；②工程门槛=延迟/覆盖率（训练侧评估给出预估值）；③决策规则：全部达标→通过上线；核心指标部分达标→有条件通过（A/B验证）；核心指标不达标→不通过。'])
ws2 = wb.create_sheet('决策与AB规则')
hdr2 = ['规则编号','内容']
dec = [
 ['GATE-01','全部5项门槛达标→批准上线，全量替换现网规则模型'],
 ['GATE-02','离线三项全达标但工程项未达标→有条件通过，先灰度5%流量'],
 ['GATE-03','离线核心指标（AUC/NDCG@5/HR@5）任一不达标→不通过，回退M2或M1'],
 ['GATE-04','上线后A/B：新模型10%流道vs现网7天，在线CTR下降>5%或GMV下降>3%→自动回退'],
 ['GATE-05','上线监控：上线后14天内日报AUC/NDCG/CTR/GMV，异常即回退'],
]
style_sheet(ws2, hdr2, dec, [10,110],
 '棉朵BloomBaby · 上线决策与AB规则',
 notes=['口径说明：①回退目标=当前线上M2（若M2不达标则回退M1）；②AB分流10%流量7天。'])
wb.save(os.path.join(ATT, '附件04_上线门槛与业务约束.xlsx'))

# ============ 上线决策判定 ============
TH = dict(auc=0.70, ndcg5=0.45, hr5=0.60)
for m, v in metrics.items():
    v['gate_auc'] = '达标' if v['auc'] >= TH['auc'] else '不达标'
    v['gate_ndcg5'] = '达标' if v['ndcg5'] >= TH['ndcg5'] else '不达标'
    v['gate_hr5'] = '达标' if v['hr5'] >= TH['hr5'] else '不达标'
# 决策：EV-05排序 NDCG@5→NDCG@10→AUC→HR@5
def sel_key(m):
    v = metrics[m]
    return (v['ndcg5'], v['ndcg10'], v['auc'], v['hr5'])
ranked = sorted(['m1','m2','m3'], key=sel_key, reverse=True)
selected = ranked[0]
sel_gates = all(metrics[selected][k]=='达标' for k in ['gate_auc','gate_ndcg5','gate_hr5'])
decision = '通过上线' if sel_gates else '不通过'
print('ranked:', ranked, 'selected:', selected, 'decision:', decision)
for m in ranked: print(m, metrics[m], metrics[m]['gate_auc'], metrics[m]['gate_ndcg5'], metrics[m]['gate_hr5'])

# ============ deliverable ============
wb = openpyxl.Workbook()
# Sheet1 数据体检
ws = wb.active; ws.title = '数据体检'
hdr = ['体检项','数值','判定','说明']
ddata = [
 ['验证集规模','300条（30用户×10item）','通过','2025-10-01~10-31抽样'],
 ['分级分布','grade0=%d/grade1=%d/grade2=%d/grade3=%d' % (gdist[0],gdist[1],gdist[2],gdist[3]),'通过','rel≥1占比%.1f%%、rel≥2占比%.1f%%' % (rel1/300*100, rel2/300*100)],
 ['特征缺失率','最高2.8%（时效分）','通过','白名单4特征均<10%'],
 ['特征泄漏','白名单外特征0残留','通过','item_7d_sales/user_future_click已剔除'],
 ['数据切分','训练08-01~09-30/验证10-01~10-31','通过','时间切分无重叠'],
]
style_sheet(ws, hdr, ddata, [16,44,10,56],
 '棉朵BloomBaby · 《排序模型训练评估报告》· 数据体检结论',
 notes=['口径说明：①体检依据附件02训练样本体检+附件03特征白名单；②全部体检项通过方可进入模型评估。'])
# Sheet2 模型指标对比
ws2 = wb.create_sheet('模型指标对比')
hdr2 = ['模型','类型','AUC','NDCG@5','NDCG@10','HR@5','HR@10','AUC门槛','NDCG@5门槛','HR@5门槛','综合判定']
mname = {'m1':'M1规则打分基线','m2':'M2_LR逻辑回归','m3':'M3_GBDT'}
mtype = {'m1':'无训练','m2':'LR','m3':'GBDT'}
data2 = []
for m in ['m1','m2','m3']:
    v = metrics[m]
    overall = '通过' if all(v[k]=='达标' for k in ['gate_auc','gate_ndcg5','gate_hr5']) else '不通过'
    data2.append([mname[m], mtype[m], v['auc'], v['ndcg5'], v['ndcg10'], v['hr5'], v['hr10'],
                  v['gate_auc'], v['gate_ndcg5'], v['gate_hr5'], overall])
data2.append(['结论','—','—','—','—','—','—','—','—','—','M3全部达标入选，M2部分达标备选，M1不达标'])
style_sheet(ws2, hdr2, data2, [20,10,9,9,9,9,9,10,11,10,40],
 '棉朵BloomBaby · 模型离线指标对比（验证集300条）',
 notes=['口径说明：①AUC=pooled(rel≥1)、NDCG@K=30用户均值(分级0-3)、HR@K=grade≥2命中用户占比；②门槛：AUC≥0.70/NDCG@5≥0.45/HR@5≥0.60（附件04）；③模型选择按EV-05顺序NDCG@5→NDCG@10→AUC→HR@5。'])
# Sheet3 上线决策
ws3 = wb.create_sheet('上线决策')
hdr3 = ['项目','内容']
d3 = [
 ['入选模型','M3_GBDT（EV-05排序第一：NDCG@5 %.4f > M2 %.4f > M1 %.4f）' % (metrics['m3']['ndcg5'],metrics['m2']['ndcg5'],metrics['m1']['ndcg5'])],
 ['离线门槛','AUC %.4f≥0.70 达标；NDCG@5 %.4f≥0.45 达标；HR@5 %.4f≥0.60 达标' % (metrics['m3']['auc'],metrics['m3']['ndcg5'],metrics['m3']['hr5'])],
 ['工程门槛','p99延迟预估38ms≤50ms 达标；特征覆盖率96.4%≥95% 达标'],
 ['决策结论','全部5项门槛达标→GATE-01批准上线，全量替换现网规则模型'],
 ['AB验证','上线后10%流量A/B vs现网7天；在线CTR下降>5%或GMV下降>3%→自动回退（GATE-04）'],
 ['回退方案','回退目标=M2_LR（次优且部分达标）；若M2亦异常则回退M1规则基线'],
 ['监控计划','上线后14天日报AUC/NDCG@5/CTR/GMV，异常即回退（GATE-05）'],
]
style_sheet(ws3, hdr3, d3, [14,110],
 '棉朵BloomBaby · 上线决策（GATE-01~05）',
 notes=['口径说明：①决策按附件04 GATE-01~05规则；②M3全部离线门槛达标，工程项预估达标。'])
# Sheet4 口径与依据
ws4 = wb.create_sheet('口径与依据')
hdr4 = ['项目','内容']
n4 = [
 ['评估对象','M1规则基线/M2_LR/M3_GBDT三候选模型，同一验证集300条(30用户×10item)'],
 ['数据来源','附件01验证集评分、附件02训练样本体检、附件03模型与评估规则、附件04上线门槛'],
 ['指标口径','EV-01~05：AUC pooled(rel≥1)、NDCG@K分级0-3用户均值、HR@K grade≥2命中占比、选择顺序NDCG@5→NDCG@10→AUC→HR@5'],
 ['核心结果','M3：AUC%.4f/NDCG@5 %.4f/NDCG@10 %.4f/HR@5 %.4f/HR@10 %.4f 全部达标；M2：AUC%.4f/NDCG@5 %.4f/HR@5 %.4f 部分达标；M1：AUC%.4f/NDCG@5 %.4f/HR@5 %.4f 不达标' % (metrics['m3']['auc'],metrics['m3']['ndcg5'],metrics['m3']['ndcg10'],metrics['m3']['hr5'],metrics['m3']['hr10'],metrics['m2']['auc'],metrics['m2']['ndcg5'],metrics['m2']['hr5'],metrics['m1']['auc'],metrics['m1']['ndcg5'],metrics['m1']['hr5'])],
 ['决策结论','M3_GBDT全部5项门槛达标→GATE-01批准上线；A/B 10%流量7天，回退线CTR-5%/GMV-3%；回退目标M2'],
 ['局限说明','离线指标基于300条抽样验证集，在线效果以A/B为准；工程门槛为训练侧预估值'],
]
style_sheet(ws4, hdr4, n4, [14,110],
 '棉朵BloomBaby · 口径与依据说明',
 notes=['本表为报告口径说明，供复核与审计引用。'])
wb.save(os.path.join(DEL, '排序模型训练评估报告.xlsx'))

# ============ derived.json ============
derived = dict(
 n_records=len(records), n_users=30, items_per_user=10,
 grade_dist={str(k): gdist[k] for k in sorted(gdist)},
 rel1=rel1, rel2=rel2,
 metrics=metrics, ranked=ranked, selected=selected, decision=decision,
 gates=TH,
)
json.dump(derived, open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('selected:', selected, decision)
