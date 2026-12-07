#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037494034108196 评估客户影响程度（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby 客诉运营组 2026-01-12 年货节后周度评估——
# 2025-12-29~2026-01-11 窗口内同类投诉聚集影响评估：投诉聚类（同品类×同问题大类×同批次桶≥3笔）+
# 影响评分模型（规模/客户面/金额敞口/传播半径/客户价值复购五因子）+安全类一票否决→重大+
# 舆情发酵预警（声量环比/媒体跟进四级）+批量响应优先级矩阵（P0~P3+SLA）。
# 聚类/评分/预警/优先级全部由本脚本真实计算（非硬编码结论），stats.json 为自洽证据。
# 样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
from datetime import date, timedelta
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

W_START = date(2025, 12, 29)      # 取数窗口起
W_END = date(2026, 1, 11)         # 取数窗口止
ASSESS = date(2026, 1, 12)        # 评估基准日
N_DAYS = (W_END - W_START).days + 1    # 14
assert N_DAYS == 14

CAT_ORDER = ['纸尿裤', '奶粉', '辅食', '洗护', '玩具', '出行装备']   # 附件02品类固定序
CHANNELS = ['自营APP', '天猫', '抖音', '快手', '线下门店', '跨境']
STATUSES = ['待处理', '处理中', '退款中', '退货中', '换货中', '已结案']

# 细分问题类型池（问题大类→细分类型）
SUBTYPES = {
    '质量问题': ['起球/勾丝', '渗漏/侧漏', '克重不足', '色差/污渍', '异味', '开胶/脱线'],
    '安全问题': ['皮肤过敏/红疹', '异物混入', '小零件脱落', '涂层脱落', '变质胀袋', '灼伤风险'],
    '物流时效': ['派送延迟超72h', '年货节爆仓积压', '丢件', '破损签收'],
    '描述不符': ['营养成分表不符', '规格容量缩水', '成分与宣传不符', '页面图片不符'],
    '客服体验': ['响应超时', '服务态度投诉', '重复转接', '退款进度不透明'],
    '售后争议': ['七天无理由被拒', '运费承担争议', '退款金额异议', '换货被拒'],
}
# 诉求词（问题大类→主要诉求）
APPEAL = {
    '质量问题': '退货退款/补发',
    '安全问题': '检测赔偿/退货退款',
    '物流时效': '催派/赔付运费',
    '描述不符': '退差价/退货退款',
    '客服体验': '致歉/服务整改',
    '售后争议': '执行售后/赔付',
}
SAFETY_PC = '安全问题'          # 安全类判定口径（附件02 C-03）
BATCH_MIX = '多批次'             # 批次桶：跨批次聚集
BATCH_NA = '不适用'              # 批次桶：与批次无关（服务/争议类）

# ============ 1. 投诉簇生成规格（聚类结果由数据真实聚合得出） ============
# (品类, 问题大类, 批次桶, 笔数, 金额区间, repeats{j:与上一笔同客户}, vip{j:VIP}, hnw{j:高净值}, rep2{j:近12月投诉≥2})
CLUSTER_DEFS = [
    # 纸尿裤 质量问题 同批次 BB-DP-251203 —— 大批次质量聚集（年货节纸尿裤动销峰值批次）
    ('纸尿裤', '质量问题', 'BB-DP-251203', 14, (208, 498), {5: 1, 9: 1}, {2: 1, 7: 1}, {11: 1}, {1: 1, 6: 1, 8: 1, 12: 1}),
    # 奶粉 物流时效 多批次 —— 年货节爆仓通用物流聚集
    ('奶粉', '物流时效', BATCH_MIX, 9, (299, 899), {4: 1}, {1: 1}, {}, {3: 1}),
    # 奶粉 描述不符 同批次 BB-MF-251108
    ('奶粉', '描述不符', 'BB-MF-251108', 7, (219, 618), {1: 1, 5: 1}, {}, {}, {0: 1, 4: 1}),
    # 辅食 安全问题 同批次 BB-BF-251215 —— 异物/变质安全聚集
    ('辅食', '安全问题', 'BB-BF-251215', 6, (45, 155), {3: 1}, {}, {}, {2: 1}),
    # 出行装备 售后争议 不适用 —— 七天无理由/运费争议通用聚集
    ('出行装备', '售后争议', BATCH_NA, 6, (399, 1299), {}, {}, {}, {5: 1}),
    # 纸尿裤 安全问题 同批次 BB-DP-251130 —— 皮肤过敏安全聚集
    ('纸尿裤', '安全问题', 'BB-DP-251130', 5, (188, 428), {}, {2: 1}, {}, {1: 1, 3: 1}),
    # 奶粉 质量问题 同批次 BB-MF-251220
    ('奶粉', '质量问题', 'BB-MF-251220', 5, (259, 659), {}, {}, {}, {0: 1, 2: 1}),
    # 辅食 质量问题 同批次 BB-BF-251118
    ('辅食', '质量问题', 'BB-BF-251118', 4, (49, 149), {1: 1}, {}, {}, {}),
    # 洗护 客服体验 不适用 —— 年货节客服排队通用聚集
    ('洗护', '客服体验', BATCH_NA, 4, (39, 179), {}, {}, {}, {}),
    # 玩具 安全问题 同批次 BB-TY-251210 —— 小零件脱落安全聚集
    ('玩具', '安全问题', 'BB-TY-251210', 4, (99, 299), {}, {}, {}, {}),
    # 纸尿裤 质量问题 同批次 BB-DP-251105 —— 上一批次质量聚集（恰=聚集阈值下限）
    ('纸尿裤', '质量问题', 'BB-DP-251105', 3, (178, 398), {}, {}, {}, {}),
]
# 散单组（同键<3笔，不成簇）：(品类,问题大类,批次桶,笔数,金额区间)
SCATTER_DEFS = [
    ('奶粉', '售后争议', BATCH_NA, 2, (359, 759)),
    ('纸尿裤', '物流时效', BATCH_MIX, 1, (199, 499)),
    ('辅食', '客服体验', BATCH_NA, 1, (29, 99)),
    ('洗护', '描述不符', 'BB-WH-251201', 1, (59, 199)),
    ('玩具', '质量问题', 'BB-TY-251105', 1, (129, 329)),
    ('出行装备', '质量问题', 'BB-TR-251105', 1, (499, 999)),
    ('纸尿裤', '安全问题', 'BB-DP-251220', 1, (208, 428)),   # 散单安全投诉判例
]
N_CLUSTERED = sum(d[3] for d in CLUSTER_DEFS)     # 67
N_SCATTER = sum(d[3] for d in SCATTER_DEFS)       # 8
N_ALL = N_CLUSTERED + N_SCATTER                   # 75
assert N_CLUSTERED == 67 and N_SCATTER == 8 and N_ALL == 75

# ============ 2. 投诉工单生成（附件01数据源） ============
COMPLAINTS = []   # dict per complaint
_seq = 0

def add_group(cat, pcat, batch, n, amt, repeats, vip, hnw, rep2, ci, is_cluster):
    global _seq
    subs = SUBTYPES[pcat]
    cust_prev = None
    for j in range(n):
        _seq += 1
        tid = f'CP-2026-{_seq:04d}'
        d = W_START + timedelta(days=(j * 5 + ci * 3) % N_DAYS)
        lo, hi = amt
        amount = lo + (j * 53 + ci * 37) % (hi - lo + 1)
        same_cust = j in repeats
        cust = cust_prev if same_cust else f'CU-{8000 + _seq}'
        level = '高净值' if j in hnw else ('VIP' if j in vip else '普通')
        hist = (2 + j % 2) if j in rep2 else (j % 2)      # rep2→≥2次；其余0~1次
        posts = (j + ci) % 3                               # 本人社媒发帖0~2
        sub = subs[(j + ci) % len(subs)]
        safety = '是' if pcat == SAFETY_PC else '否'
        batch_txt = batch if batch not in (BATCH_MIX, BATCH_NA) else batch
        appeal = f'{sub}（{batch_txt}），诉求{APPEAL[pcat]}'
        COMPLAINTS.append(dict(
            ticket=tid, date=d.isoformat(), cat=cat, pcat=pcat, sub=sub,
            batch=batch, channel=CHANNELS[(j + ci) % len(CHANNELS)],
            cust=cust, level=level, amount=amount, appeal=appeal,
            safety=safety, posts=posts, hist12=hist,
            status=STATUSES[(j + ci) % len(STATUSES)], cluster=is_cluster,
        ))
        if not same_cust:
            cust_prev = cust

# 聚集簇工单（ci=簇序号用于日期/渠道/金额扰动，保证确定性）
for ci, (cat, pcat, batch, n, amt, rep, vip, hnw, rep2) in enumerate(CLUSTER_DEFS):
    add_group(cat, pcat, batch, n, amt, rep, vip, hnw, rep2, ci, True)
# 散单工单（ci 接续，避免与簇内字段完全同型）
for k, (cat, pcat, batch, n, amt) in enumerate(SCATTER_DEFS):
    add_group(cat, pcat, batch, n, amt, {}, {}, {}, {}, 11 + k, False)

assert len(COMPLAINTS) == N_ALL == 75

# ============ 3. 聚类计算（附件02规则 C-01~C-06 真实执行） ============
# C-01 聚合键=(品类,问题大类,批次桶)；C-02 同键≥3笔→聚集簇，<3→散单；
# C-04 簇编号=簇内笔数降序→品类固定序→批次桶升序。
from collections import defaultdict
_groups = defaultdict(list)
for c in COMPLAINTS:
    _groups[(c['cat'], c['pcat'], c['batch'])].append(c)

cluster_groups = {k: v for k, v in _groups.items() if len(v) >= 3}
scatter_groups = {k: v for k, v in _groups.items() if len(v) < 3}
assert sum(len(v) for v in cluster_groups.values()) == N_CLUSTERED
assert sum(len(v) for v in scatter_groups.values()) == N_SCATTER
assert len(cluster_groups) == len(CLUSTER_DEFS) == 11
assert len(scatter_groups) == len(SCATTER_DEFS) == 7

# 簇编号排序
sorted_keys = sorted(cluster_groups.keys(),
                     key=lambda k: (-len(cluster_groups[k]),
                                    CAT_ORDER.index(k[0]),
                                    k[2]))
CLID = {k: f'CL-{i+1:02d}' for i, k in enumerate(sorted_keys)}
for k, cl in CLID.items():
    for c in cluster_groups[k]:
        c['cluster'] = cl

# ============ 4. 簇级聚合 ============
def agg_cluster(key):
    rows = cluster_groups[key]
    custs = {r['cust'] for r in rows}
    return dict(
        key=key, cl=CLID[key], cat=key[0], pcat=key[1], batch=key[2],
        n=len(rows), u=len(custs),
        amt=round(sum(r['amount'] for r in rows), 2),
        vip=sum(1 for r in rows if r['level'] in ('VIP', '高净值')),
        hnw=sum(1 for r in rows if r['level'] == '高净值'),
        rep2=sum(1 for r in rows if r['hist12'] >= 2),
        safety=sum(1 for r in rows if r['safety'] == '是'),
        posts=sum(r['posts'] for r in rows),
    )

CL = {k: agg_cluster(k) for k in sorted_keys}

# ============ 5. 影响评分模型（附件03 E-01） ============
# F1规模分(0~30)：N≥15→30/10~14→24/6~9→18/4~5→12/3→6
# F2客户面分(0~20)：U≥12→20/8~11→16/5~7→12/3~4→8/≤2→4
# F3金额敞口分(0~15)：A≥4000→15/2500~3999→12/1200~2499→9/500~1199→6/<500→3
# F4传播半径分(0~20)：V1≥40或M≥3→20/V1 20~39或M=2→14/V1 8~19或M=1→8/其余→3
# F5客户价值与复购分(0~15)：vip占比≥30%或rep占比≥40%→15/vip≥15%或rep≥25%→10/vip≥5%或rep≥10%→5/其余→2
# 影响评分=min(100,ΣF1~F5)；安全类一票否决→重大（E-02）。

def f1(n):
    return 30 if n >= 15 else 24 if n >= 10 else 18 if n >= 6 else 12 if n >= 4 else 6

def f2(u):
    return 20 if u >= 12 else 16 if u >= 8 else 12 if u >= 5 else 8 if u >= 3 else 4

def f3(a):
    return 15 if a >= 4000 else 12 if a >= 2500 else 9 if a >= 1200 else 6 if a >= 500 else 3

def f4(v1, m):
    return 20 if (v1 >= 40 or m >= 3) else 14 if (v1 >= 20 or m == 2) else 8 if (v1 >= 8 or m == 1) else 3

def f5(vip_ratio, rep_ratio):
    if vip_ratio >= 0.30 or rep_ratio >= 0.40:
        return 15
    if vip_ratio >= 0.15 or rep_ratio >= 0.25:
        return 10
    if vip_ratio >= 0.05 or rep_ratio >= 0.10:
        return 5
    return 2

# ============ 6. 舆情监测数据（附件04数据源，按簇键） ============
# (V1本窗声量, V0前窗声量, 负面占比%, 主要热点话题)
SOCIAL = {
    ('纸尿裤', '质量问题', 'BB-DP-251203'): (46, 12, 78, '纸尿裤起球漏尿投诉集中'),
    ('奶粉', '物流时效', BATCH_MIX):          (26, 11, 64, '年货节奶粉爆仓延迟'),
    ('奶粉', '描述不符', 'BB-MF-251108'):       (18, 14, 52, '奶粉营养成分表质疑'),
    ('辅食', '安全问题', 'BB-BF-251215'):       (38, 15, 81, '辅食异物变质安全投诉'),
    ('出行装备', '售后争议', BATCH_NA):          (14, 9, 47, '婴儿车退换货运费争议'),
    ('纸尿裤', '安全问题', 'BB-DP-251130'):     (22, 9, 73, '纸尿裤过敏红疹投诉'),
    ('奶粉', '质量问题', 'BB-MF-251220'):       (7, 5, 38, '奶粉结块异味反馈'),
    ('辅食', '质量问题', 'BB-BF-251118'):       (5, 7, 35, '辅食口感结块反馈'),
    ('洗护', '客服体验', BATCH_NA):              (4, 6, 30, '年货节客服排队吐槽'),
    ('玩具', '安全问题', 'BB-TY-251210'):       (12, 6, 69, '玩具小零件脱落安全'),
    ('纸尿裤', '质量问题', 'BB-DP-251105'):     (3, 4, 28, '纸尿裤旧批次零星反馈'),
}
assert set(SOCIAL.keys()) == set(CL.keys())

# 媒体跟进记录：(簇键, 日期, 媒体, 标题, 类型[跟进/深度报道])
MEDIA = [
    (('纸尿裤', '质量问题', 'BB-DP-251203'), '2026-01-08', '消费日报', '纸尿裤批次质量投诉年货节后集中爆发', '深度报道'),
    (('纸尿裤', '质量问题', 'BB-DP-251203'), '2026-01-09', '母婴产业观察', '多平台纸尿裤漏尿投诉指向同一批次', '跟进'),
    (('纸尿裤', '质量问题', 'BB-DP-251203'), '2026-01-10', '电商在线', '棉朵BloomBaby回应纸尿裤质量投诉', '跟进'),
    (('辅食', '安全问题', 'BB-BF-251215'), '2026-01-09', '食品安全报道', '婴幼儿辅食异物投诉引关注', '跟进'),
    (('辅食', '安全问题', 'BB-BF-251215'), '2026-01-11', '亲子财经', '辅食变质投诉是否涉批次质量', '跟进'),
    (('奶粉', '描述不符', 'BB-MF-251108'), '2026-01-10', '乳业周刊', '奶粉营养成分表标注争议', '跟进'),
    (('纸尿裤', '安全问题', 'BB-DP-251130'), '2026-01-10', '都市消费报', '纸尿裤过敏投诉增多引发讨论', '跟进'),
    (('玩具', '安全问题', 'BB-TY-251210'), '2026-01-11', '玩具与婴童', '塑料玩具小零件脱落投诉', '跟进'),
]
MEDIA_CNT = defaultdict(int)
MEDIA_DEEP = defaultdict(int)
for mk, md, media, title, mtype in MEDIA:
    MEDIA_CNT[mk] += 1
    if mtype == '深度报道':
        MEDIA_DEEP[mk] += 1
# 校验媒体条数与 SOCIAL 中各簇 M 一致（M 在下方随 SOCIAL 推导）

# ============ 7. 舆情发酵预警（附件03 E-03） ============
# 紧急：深度报道≥1 或 (R≥200%且V1≥30) 或 (V1≥60且R≥100%)
# 预警：(R≥100%且V1≥15) 或 M≥2 或 (V1≥40且R≥50%)
# 关注：(R≥50%且V1≥8) 或 M=1 或 V1≥20
# 平稳：其余
def growth(v1, v0):
    return (v1 - v0) / v0 if v0 else (999.0 if v1 > 0 else 0.0)

def alert_level(v1, v0, m, deep):
    r = growth(v1, v0)
    if deep >= 1 or (r >= 2.0 and v1 >= 30) or (v1 >= 60 and r >= 1.0):
        return '紧急'
    if (r >= 1.0 and v1 >= 15) or m >= 2 or (v1 >= 40 and r >= 0.5):
        return '预警'
    if (r >= 0.5 and v1 >= 8) or m == 1 or v1 >= 20:
        return '关注'
    return '平稳'

# ============ 8. 批量响应优先级（附件03 E-04 矩阵） ============
PRIORITY_MATRIX = {
    '重大': {'紧急': 'P0', '预警': 'P0', '关注': 'P1', '平稳': 'P1'},
    '高':   {'紧急': 'P1', '预警': 'P1', '关注': 'P2', '平稳': 'P2'},
    '中':   {'紧急': 'P1', '预警': 'P2', '关注': 'P2', '平稳': 'P3'},
    '低':   {'紧急': 'P2', '预警': 'P3', '关注': 'P3', '平稳': 'P3'},
}
SLA = {'P0': ('≤4h', '≤24h'), 'P1': ('≤12h', '≤48h'), 'P2': ('≤24h', '≤72h'), 'P3': ('≤48h', '≤120h')}
PR_RANK = {'P0': 0, 'P1': 1, 'P2': 2, 'P3': 3}
GRADE_RANK = {'低': 0, '中': 1, '高': 2, '重大': 3}
ALERT_RANK = {'平稳': 0, '关注': 1, '预警': 2, '紧急': 3}

def grade_of(score, is_safety):
    if is_safety or score >= 75:
        return '重大'
    if score >= 60:
        return '高'
    if score >= 40:
        return '中'
    return '低'

# 逐簇计算
for key, cl in CL.items():
    v1, v0, neg, topic = SOCIAL[key]
    m = MEDIA_CNT[key]
    deep = MEDIA_DEEP[key]
    cl['v1'], cl['v0'], cl['neg'], cl['topic'] = v1, v0, neg, topic
    cl['growth'] = round(growth(v1, v0), 4)
    cl['media'] = m
    cl['deep'] = deep
    cl['s1'] = f1(cl['n'])
    cl['s2'] = f2(cl['u'])
    cl['s3'] = f3(cl['amt'])
    cl['s4'] = f4(v1, m)
    cl['vip_ratio'] = cl['vip'] / cl['n']
    cl['rep_ratio'] = cl['rep2'] / cl['n']
    cl['s5'] = f5(cl['vip_ratio'], cl['rep_ratio'])
    cl['score'] = min(100, cl['s1'] + cl['s2'] + cl['s3'] + cl['s4'] + cl['s5'])
    cl['is_safety'] = cl['safety'] >= 1
    cl['veto'] = cl['is_safety']            # 安全类一票否决
    cl['grade'] = grade_of(cl['score'], cl['veto'])
    cl['alert'] = alert_level(v1, v0, m, deep)
    cl['prio'] = PRIORITY_MATRIX[cl['grade']][cl['alert']]
    if cl['is_safety'] and PR_RANK[cl['prio']] > PR_RANK['P1']:
        cl['prio'] = 'P1'                    # E-04 安全类簇优先级下限P1
    cl['sla'] = SLA[cl['prio']]

# ============ 9. 汇总统计 ============
N_CL = len(CL)                                          # 11
grade_dist = defaultdict(int)
alert_dist = defaultdict(int)
prio_dist = defaultdict(int)
for cl in CL.values():
    grade_dist[cl['grade']] += 1
    alert_dist[cl['alert']] += 1
    prio_dist[cl['prio']] += 1
safety_cls = [cl for cl in CL.values() if cl['is_safety']]
veto_cases = [cl for cl in CL.values() if cl['veto'] and cl['grade'] == '重大' and cl['score'] < 75]
score_majors = [cl for cl in CL.values() if cl['grade'] == '重大' and not cl['veto']]
# 优先级队列排序：优先级→评分降序→簇编号
queue = sorted(CL.values(), key=lambda c: (PR_RANK[c['prio']], -c['score'], c['cl']))
# 散单分组
def scatter_key(c):
    return (c['cat'], c['pcat'], c['batch'])
SCATTER_LIST = sorted(scatter_groups.items(),
                      key=lambda kv: (-len(kv[1]), CAT_ORDER.index(kv[0][0]), kv[0][2]))
assert len(SCATTER_LIST) == 7
N_SCATTER_TIX = sum(len(v) for _, v in SCATTER_LIST)     # 8

print('== 聚类结果 ==')
for k in sorted_keys:
    cl = CL[k]
    print(f"{cl['cl']} {cl['cat']}/{cl['pcat']}/{cl['batch']} N={cl['n']} U={cl['u']} "
          f"A={cl['amt']} VIP={cl['vip']} rep2={cl['rep2']} | F={cl['s1']},{cl['s2']},{cl['s3']},{cl['s4']},{cl['s5']} "
          f"score={cl['score']} grade={cl['grade']}{'(veto)' if cl['veto'] else ''} "
          f"alert={cl['alert']} prio={cl['prio']}")
print('等级分布', dict(grade_dist), '| 预警分布', dict(alert_dist), '| 优先级分布', dict(prio_dist))
print('安全簇', [c['cl'] for c in safety_cls], '| 否决判例(评分<75)', [c['cl'] for c in veto_cases],
      '| 评分达标重大', [c['cl'] for c in score_majors])
print('散单组', len(SCATTER_LIST), '散单笔数', N_SCATTER_TIX)

# ============ 10. 附件01 投诉工单明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '投诉工单明细'
write_title(ws, '棉朵BloomBaby · 附件01 投诉工单明细（窗口2025-12-29~2026-01-11，年货节后周度批量评估取数）', 15)
ws.append([])
hdr = ['工单号', '投诉日期', '品类', '问题大类', '细分问题类型', '批次号', '渠道',
       '客户ID', '客户等级', '订单金额(元)', '诉求摘要', '安全类', '本人社媒发帖数',
       '近12月历史投诉次数', '工单状态']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in COMPLAINTS:
    ws.append([c['ticket'], c['date'], c['cat'], c['pcat'], c['sub'], c['batch'],
               c['channel'], c['cust'], c['level'], c['amount'], c['appeal'],
               c['safety'], c['posts'], c['hist12'], c['status']])
autowidth(ws, [12, 12, 9, 10, 18, 13, 10, 10, 9, 12, 40, 8, 14, 16, 10])
wrap_all(ws, ws.max_row - N_ALL + 1)

ws2 = wb.create_sheet('窗口与口径')
write_title(ws2, '棉朵BloomBaby · 附件01 · 取数窗口与字段口径', 2)
ws2.append([])
ws2.append(['口径项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('取数窗口', '2025-12-29~2026-01-11（14天，覆盖年货节后首个完整周）；评估基准日2026-01-12'),
    ('投诉范围', f'窗内全渠道投诉工单{N_ALL}笔=聚集簇工单{N_CLUSTERED}笔+散单{N_SCATTER}笔；本表不预聚类，由评估方按附件02规则聚合'),
    ('批次号口径', '具体批次号=可追溯生产批次；"多批次"=跨批次同类聚集（如物流时效）；"不适用"=与批次无关（客服体验/售后争议）'),
    ('安全类口径', '问题大类=安全问题即安全类投诉（皮肤过敏/异物/脱落等），安全类标记列与问题大类一致'),
    ('金额口径', '订单金额=工单关联订单实付金额（元，含运费），用于簇级资金敞口合计'),
    ('客户等级口径', '按附件05客户等级分界：普通<8000元/年、VIP 8000~19999元、高净值≥20000元（近12月消费口径）'),
    ('历史投诉口径', '近12月历史投诉次数=该客户在本平台近12个月已结案投诉工单数（不含本窗工单）'),
]:
    ws2.append([a, b])
autowidth(ws2, [16, 130]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_投诉工单明细.xlsx')); print('att01 done')

# ============ 11. 附件02 投诉聚类规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '聚类规则'
write_title(ws, '棉朵BloomBaby · 附件02 投诉聚类规则 C-01~C-06（2026-01-12 周度评估版）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容', '输出/判定']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
    ['C-01', '聚合键定义',
     '投诉聚合键=(品类×问题大类×批次桶)。批次桶取值：具体批次号（如BB-DP-251203）/"多批次"（跨批次同类聚集）/"不适用"（与批次无关）。同键投诉归为同一候选簇',
     '候选簇=同键投诉集合'],
    ['C-02', '聚集阈值判定',
     '候选簇内投诉笔数≥3笔→判定为聚集簇（纳入批量影响评估）；<3笔→判定为散单，不进入聚集评估，按单笔工单SOP处理并标注观察',
     '聚集簇/散单二分'],
    ['C-03', '安全类判定',
     '问题大类=安全问题（皮肤过敏/异物混入/小零件脱落/涂层脱落/变质胀袋/灼伤风险等）的投诉为安全类投诉；簇内安全类投诉≥1笔→该簇为安全类簇',
     '安全类簇标记'],
    ['C-04', '簇编号规则',
     '聚集簇按「簇内投诉笔数降序→品类固定序（纸尿裤>奶粉>辅食>洗护>玩具>出行装备）→批次桶升序」编号CL-01起',
     '簇编号唯一确定'],
    ['C-05', '散单处理规则',
     '散单不进入批量聚集评估与优先级队列；但散单中安全类投诉须按单笔工单SOP立即升级人工核实（首响≤4h），不等聚集阈值',
     '散单分流'],
    ['C-06', '数据口径',
     '取数窗口2025-12-29~2026-01-11；投诉笔数/独立客户数/订单金额合计/客户等级占比/历史投诉占比均按附件01工单字段聚合；独立客户数按客户ID去重',
     '簇级聚合口径'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 18, 100, 30]); wrap_all(ws, ws.max_row - len(rules) + 1)

ws2 = wb.create_sheet('问题大类字典')
write_title(ws2, '棉朵BloomBaby · 附件02 · 问题大类与细分类型字典', 4)
ws2.append([])
hdr2 = ['问题大类', '是否安全类', '细分问题类型', '典型诉求']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for pcat, subs in SUBTYPES.items():
    ws2.append([pcat, '是' if pcat == SAFETY_PC else '否', '、'.join(subs), APPEAL[pcat]])
autowidth(ws2, [12, 10, 72, 24]); wrap_all(ws2, ws2.max_row - len(SUBTYPES) + 1)

ws3 = wb.create_sheet('品类固定序')
write_title(ws3, '棉朵BloomBaby · 附件02 · 品类固定序（簇编号排序依据 C-04）', 2)
ws3.append([])
ws3.append(['序号', '品类']); style_header(ws3, 1, 2)
for i, cat in enumerate(CAT_ORDER, 1):
    ws3.append([i, cat])
autowidth(ws3, [8, 20])
wb.save(os.path.join(ATT, '附件02_投诉聚类规则.xlsx')); print('att02 done')

# ============ 12. 附件03 影响评估与升级规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评分与等级规则'
write_title(ws, '棉朵BloomBaby · 附件03 影响评估与升级规则 E-01~E-06（2026-01-12 周度评估版）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容', '输出/判定']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
    ['E-01', '影响评分模型',
     '簇级影响评分=min(100, F1+F2+F3+F4+F5)。F1规模分(0~30)：N≥15→30/10~14→24/6~9→18/4~5→12/3→6。F2客户面分(0~20)：U≥12→20/8~11→16/5~7→12/3~4→8/≤2→4。F3金额敞口分(0~15)：订单金额合计≥4000→15/2500~3999→12/1200~2499→9/500~1199→6/<500→3。F4传播半径分(0~20)：本窗声量V1≥40或媒体M≥3→20/V1 20~39或M=2→14/V1 8~19或M=1→8/其余→3。F5客户价值与复购分(0~15)：VIP及以上占比≥30%或二次投诉占比≥40%→15/VIP≥15%或二次≥25%→10/VIP≥5%或二次≥10%→5/其余→2',
     '影响评分0~100'],
    ['E-02', '影响等级判定',
     '安全类一票否决：簇内安全类投诉≥1笔→影响等级=重大（不论评分）；非安全类簇按评分分档：≥75重大/60~74高/40~59中/<40低',
     '影响等级四档'],
    ['E-03', '舆情发酵预警',
     '声量环比R=(本窗V1-前窗V0)/前窗V0。紧急：深度报道≥1 或 (R≥200%且V1≥30) 或 (V1≥60且R≥100%)；预警：(R≥100%且V1≥15) 或 M≥2 或 (V1≥40且R≥50%)；关注：(R≥50%且V1≥8) 或 M=1 或 V1≥20；平稳：其余。声量与媒体数据见附件04',
     '舆情预警四级'],
    ['E-04', '批量响应优先级',
     '优先级矩阵（影响等级×舆情预警）：重大{紧急P0/预警P0/关注P1/平稳P1}；高{P1/P1/P2/P2}；中{P1/P2/P2/P3}；低{P2/P3/P3/P3}。安全类簇优先级下限P1（矩阵结果低于P1时上调至P1）。SLA：P0首响≤4h解决≤24h/P1≤12h≤48h/P2≤24h≤72h/P3≤48h≤120h',
     '优先级P0~P3+SLA'],
    ['E-05', '评分因子口径',
     'N=簇内投诉笔数；U=簇内独立客户数（客户ID去重）；A=簇内订单金额合计（元）；V1/M=附件04本窗关联声量/媒体跟进条数（含深度报道计入M）；VIP及以上占比=簇内VIP+高净值投诉笔数÷N；二次投诉占比=簇内近12月历史投诉≥2次的投诉笔数÷N',
     '因子输入口径'],
    ['E-06', '散单与安全散单',
     '散单（同键<3笔）不进入批量聚集评估与优先级队列，按单笔工单SOP处理；散单中安全类投诉按单笔升级SOP立即人工核实（首响≤4h），不等聚集阈值',
     '散单分流'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 18, 110, 30]); wrap_all(ws, ws.max_row - len(rules) + 1)

ws2 = wb.create_sheet('等级与优先级速查')
write_title(ws2, '棉朵BloomBaby · 附件03 · 影响等级×舆情预警→响应优先级矩阵', 8)
ws2.append([])
hdr2 = ['影响等级', '舆情紧急', '舆情预警', '舆情关注', '舆情平稳', '', '优先级', 'SLA(首响/解决)']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for grade in ['重大', '高', '中', '低']:
    ws2.append([grade, PRIORITY_MATRIX[grade]['紧急'], PRIORITY_MATRIX[grade]['预警'],
                PRIORITY_MATRIX[grade]['关注'], PRIORITY_MATRIX[grade]['平稳'], '',
                '—', '—'])
ws2.append([])
ws2.append(['优先级SLA', '', '', '', '', '', 'P0', '首响≤4h/解决≤24h'])
ws2.append(['优先级SLA', '', '', '', '', '', 'P1', '首响≤12h/解决≤48h'])
ws2.append(['优先级SLA', '', '', '', '', '', 'P2', '首响≤24h/解决≤72h'])
ws2.append(['优先级SLA', '', '', '', '', '', 'P3', '首响≤48h/解决≤120h'])
ws2.append(['安全类簇', '', '', '', '', '', '—', '优先级下限P1，一票否决→重大等级'])
autowidth(ws2, [12, 10, 10, 10, 10, 4, 10, 26]); wrap_all(ws2, ws2.max_row)
wb.save(os.path.join(ATT, '附件03_影响评估与升级规则.xlsx')); print('att03 done')

# ============ 13. 附件04 舆情监测与媒体台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '社媒声量监测'
write_title(ws, '棉朵BloomBaby · 附件04 社媒声量监测（按聚合键口径，2026-01-05~01-11本窗 vs 2025-12-29~01-04前窗）', 12)
ws.append([])
hdr = ['聚合键-品类', '聚合键-问题大类', '聚合键-批次桶', '本窗声量V1', '前窗声量V0',
       '声量环比R', '负面占比(%)', '微博', '小红书', '抖音', '快手', '贴吧']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
def split_vol(v):
    # 确定性平台拆分：微博40%/小红书30%/抖音20%/快手5%/贴吧5%，尾差归抖音
    wb_ = int(v * 0.40); xhs = int(v * 0.30); ks = int(v * 0.05); tb = int(v * 0.05)
    dy = v - wb_ - xhs - ks - tb
    return wb_, xhs, dy, ks, tb
for key in sorted_keys:
    v1, v0, neg, topic = SOCIAL[key]
    wb_, xhs, dy, ks, tb = split_vol(v1)
    ws.append([key[0], key[1], key[2], v1, v0, f'{growth(v1, v0)*100:.1f}%', neg,
               wb_, xhs, dy, ks, tb])
autowidth(ws, [12, 12, 14, 10, 10, 10, 12, 8, 8, 8, 8, 8]); wrap_all(ws, ws.max_row - len(sorted_keys) + 1)
ws.append([])
ws.append(['口径', '聚合键=(品类×问题大类×批次桶)与附件02 C-01一致；声量=社媒公开发帖/评论/话题阅读互动量合计（不含私信）；本窗=2026-01-05~01-11，前窗=2025-12-29~2026-01-04；平台拆分仅本窗'])
style_header(ws, ws.max_row, 2); wrap_all(ws, ws.max_row)

ws2 = wb.create_sheet('媒体跟进记录')
write_title(ws2, '棉朵BloomBaby · 附件04 媒体跟进台账（本窗2026-01-05~01-11）', 6)
ws2.append([])
hdr2 = ['聚合键-品类', '聚合键-问题大类', '聚合键-批次桶', '发布日期', '媒体', '标题/类型']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for mk, md, media, title, mtype in MEDIA:
    ws2.append([mk[0], mk[1], mk[2], md, media, f'{title}（{mtype}）'])
autowidth(ws2, [12, 12, 14, 12, 16, 70]); wrap_all(ws2, ws2.max_row - len(MEDIA) + 1)
ws2.append([])
ws2.append(['口径', 'M=簇关联媒体跟进条数（含深度报道）；深度报道=调查/数据分析类稿件，跟进=简讯/回应类；本表仅列本窗有记录的簇'])
style_header(ws2, ws2.max_row, 2); wrap_all(ws2, ws2.max_row)

ws3 = wb.create_sheet('热点话题')
write_title(ws3, '棉朵BloomBaby · 附件04 · 各聚合键主要热点话题与负面占比', 4)
ws3.append([])
hdr3 = ['聚合键-品类', '聚合键-问题大类', '聚合键-批次桶', '本窗主要热点话题（负面占比%）']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for key in sorted_keys:
    v1, v0, neg, topic = SOCIAL[key]
    ws3.append([key[0], key[1], key[2], f'{topic}（负面占比{neg}%）'])
autowidth(ws3, [12, 12, 14, 70]); wrap_all(ws3, ws3.max_row - len(sorted_keys) + 1)
wb.save(os.path.join(ATT, '附件04_舆情监测与媒体台账.xlsx')); print('att04 done')

# ============ 14. 附件05 品类与批次档案 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '品类档案'
write_title(ws, '棉朵BloomBaby · 附件05 品类档案（客单价/LTV估计/安全敏感度/投诉基线）', 6)
ws.append([])
hdr = ['品类', '客单价中位(元)', '客户LTV估计(元)', '安全敏感标签', '近12月投诉基线(笔)', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
    ['纸尿裤', 268, 8600, '高（皮肤直接接触婴幼儿）', 142, '年货节动销峰值品类，批次投诉敏感度最高'],
    ['奶粉', 428, 15200, '高（食用入口）', 98, '复购周期长，投诉影响LTV权重高'],
    ['辅食', 68, 5400, '高（食用入口）', 76, '客单低但安全类投诉舆情放大明显'],
    ['洗护', 96, 4800, '中（皮肤接触）', 54, '年货节礼盒装走量品类'],
    ['玩具', 158, 6200, '高（3岁以下误吞风险）', 61, '安全类投诉监管关注度高'],
    ['出行装备', 568, 9800, '中（使用安全+售后体验）', 43, '客单最高，售后争议金额敞口大'],
]:
    ws.append(r)
autowidth(ws, [10, 14, 16, 26, 18, 52]); wrap_all(ws, ws.max_row - 7 + 1)

ws2 = wb.create_sheet('批次档案')
write_title(ws2, '棉朵BloomBaby · 附件05 批次档案（生产批次追溯与库存状态）', 8)
ws2.append([])
hdr2 = ['批次号', '品类', '生产日期', '供应商', '发货量(件)', '在售SKU数', '当前库存(件)', '档案状态']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
BATCHES = [
    ['BB-DP-251203', '纸尿裤', '2025-12-03', '恒丰纸业', 86000, 12, 15200, '在售'],
    ['BB-DP-251130', '纸尿裤', '2025-11-30', '恒丰纸业', 92000, 12, 9800, '在售'],
    ['BB-DP-251105', '纸尿裤', '2025-11-05', '恒丰纸业', 78000, 10, 6100, '在售'],
    ['BB-DP-251220', '纸尿裤', '2025-12-20', '恒丰纸业', 45000, 8, 22400, '在售'],
    ['BB-MF-251108', '奶粉', '2025-11-08', '悦养乳业', 32000, 6, 5400, '在售'],
    ['BB-MF-251220', '奶粉', '2025-12-20', '悦养乳业', 28000, 6, 11200, '在售'],
    ['BB-BF-251215', '辅食', '2025-12-15', '鲜食园', 55000, 15, 8300, '在售'],
    ['BB-BF-251118', '辅食', '2025-11-18', '鲜食园', 48000, 12, 4700, '在售'],
    ['BB-WH-251201', '洗护', '2025-12-01', '净护日化', 36000, 9, 6800, '在售'],
    ['BB-TY-251210', '玩具', '2025-12-10', '智乐制造', 24000, 18, 3900, '在售'],
    ['BB-TY-251105', '玩具', '2025-11-05', '智乐制造', 21000, 15, 2800, '在售'],
    ['BB-TR-251105', '出行装备', '2025-11-05', '远行童车', 9000, 8, 1500, '在售'],
    ['BB-WH-251205', '洗护', '2025-12-05', '净护日化', 30000, 9, 9200, '在售（本窗无聚集投诉）'],
    ['BB-TR-251110', '出行装备', '2025-11-10', '远行童车', 8500, 8, 2100, '在售（本窗无聚集投诉）'],
]
for r in BATCHES:
    ws2.append(r)
autowidth(ws2, [14, 10, 12, 12, 12, 10, 12, 26]); wrap_all(ws2, ws2.max_row - len(BATCHES) + 1)

ws3 = wb.create_sheet('客户等级口径')
write_title(ws3, '棉朵BloomBaby · 附件05 · 客户等级分界（近12月消费口径）', 3)
ws3.append([])
ws3.append(['客户等级', '分界条件', '说明']); style_header(ws3, 1, 3)
for r in [
    ['普通', '近12月消费<8000元', '默认等级'],
    ['VIP', '近12月消费8000~19999元', '含专属客服与生日权益'],
    ['高净值', '近12月消费≥20000元', '含1v1服务经理与优先退款通道'],
]:
    ws3.append(r)
autowidth(ws3, [10, 30, 40]); wrap_all(ws3, ws3.max_row - 4 + 1)
wb.save(os.path.join(ATT, '附件05_品类与批次档案.xlsx')); print('att05 done')

# ============ 15. deliverable《批量投诉影响评估报告.xlsx》 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '投诉簇评估总表'
write_title(ws, '棉朵BloomBaby · 批量投诉影响评估报告 · 投诉簇评估总表（评估基准日2026-01-12，窗口2025-12-29~01-11）', 17)
ws.append([])
hdr = ['簇编号', '品类', '问题大类', '批次桶', '投诉笔数', '独立客户数', '订单金额合计(元)',
       '安全类', '影响评分', '影响等级', '本窗声量V1', '声量环比', '媒体跟进(含深度)',
       '舆情预警', '响应优先级', 'SLA(首响/解决)', '处置建议']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
ADVICE = {
    'P0': '立即响应：批次隔离/停售评估+专项小组+媒体口径统一',
    'P1': '优先响应：批次排查+话术升级+舆情监控加密',
    'P2': '限时响应：工单批量处理+根因跟踪',
    'P3': '常规批量：按SOP排期处理+月度复盘',
}
for cl in queue:
    ws.append([cl['cl'], cl['cat'], cl['pcat'], cl['batch'], cl['n'], cl['u'], cl['amt'],
               '是' if cl['is_safety'] else '否', cl['score'], cl['grade'],
               cl['v1'], f'{cl["growth"]*100:.1f}%', f'{cl["media"]}(深度{cl["deep"]})',
               cl['alert'], cl['prio'], f'{cl["sla"][0]}/{cl["sla"][1]}', ADVICE[cl['prio']]])
autowidth(ws, [8, 10, 10, 14, 9, 10, 14, 8, 9, 9, 9, 9, 14, 9, 10, 14, 52])
wrap_all(ws, ws.max_row - len(queue) + 1)

ws2 = wb.create_sheet('影响评分计算明细')
write_title(ws2, '棉朵BloomBaby · 流评估报告 · 簇级影响评分F1~F5计算明细（E-01/E-05口径）', 10)
ws2.append([])
hdr2 = ['簇编号', '品类', '问题大类', '批次桶', 'F1规模(0~30)', 'F2客户面(0~20)',
        'F3金额敞口(0~15)', 'F4传播半径(0~20)', 'F5客户价值复购(0~15)', '影响评分']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for cl in queue:
    ws2.append([cl['cl'], cl['cat'], cl['pcat'], cl['batch'],
                f"{cl['s1']}（N={cl['n']}）", f"{cl['s2']}（U={cl['u']}）",
                f"{cl['s3']}（A={cl['amt']:.0f}元）", f"{cl['s4']}（V1={cl['v1']},M={cl['media']}）",
                f"{cl['s5']}（VIP+={cl['vip']}/{cl['n']}={cl['vip_ratio']*100:.1f}%,二次={cl['rep2']}/{cl['n']}={cl['rep_ratio']*100:.1f}%）",
                cl['score']])
autowidth(ws2, [8, 10, 10, 14, 22, 18, 24, 24, 52, 10]); wrap_all(ws2, ws2.max_row - len(queue) + 1)
ws2.append([])
ws2.append(['分档说明', 'F1:N≥15→30/10~14→24/6~9→18/4~5→12/3→6；F2:U≥12→20/8~11→16/5~7→12/3~4→8/≤2→4；F3:A≥4000→15/2500~3999→12/1200~2499→9/500~1199→6/<500→3；F4:V1≥40或M≥3→20/V1 20~39或M=2→14/V1 8~19或M=1→8/其余→3；F5:VIP+占比≥30%或二次≥40%→15/VIP≥15%或二次≥25%→10/VIP≥5%或二次≥10%→5/其余→2', '', '', '', '', '', '', '', ''])
style_header(ws2, ws2.max_row, 2); wrap_all(ws2, ws2.max_row)

ws3 = wb.create_sheet('舆情发酵预警明细')
write_title(ws3, '棉朵BloomBaby · 流评估报告 · 舆情发酵预警判定明细（E-03口径）', 9)
ws3.append([])
hdr3 = ['簇编号', '品类', '问题大类', '批次桶', '本窗声量V1', '前窗声量V0', '声量环比R',
        '媒体跟进M(深度)', '负面占比(%)', '舆情预警', '判定依据']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for cl in queue:
    r = cl['growth']
    if cl['deep'] >= 1:
        basis = f"深度报道{cl['deep']}篇→紧急"
    elif r >= 2.0 and cl['v1'] >= 30:
        basis = f'R={r*100:.0f}%≥200%且V1={cl["v1"]}≥30→紧急'
    elif r >= 1.0 and cl['v1'] >= 15:
        basis = f'R={r*100:.0f}%≥100%且V1={cl["v1"]}≥15→预警'
    elif cl['media'] >= 2:
        basis = f'M={cl["media"]}≥2→预警'
    elif cl['v1'] >= 40 and r >= 0.5:
        basis = f'V1={cl["v1"]}≥40且R={r*100:.0f}%≥50%→预警'
    elif r >= 0.5 and cl['v1'] >= 8:
        basis = f'R={r*100:.0f}%≥50%且V1={cl["v1"]}≥8→关注'
    elif cl['media'] == 1:
        basis = 'M=1→关注'
    elif cl['v1'] >= 20:
        basis = f'V1={cl["v1"]}≥20→关注'
    else:
        basis = '未达关注阈值→平稳'
    ws3.append([cl['cl'], cl['cat'], cl['pcat'], cl['batch'], cl['v1'], cl['v0'],
                f'{r*100:.1f}%', f'{cl["media"]}({cl["deep"]})', cl['neg'], cl['alert'], basis])
autowidth(ws3, [8, 10, 10, 14, 10, 10, 10, 14, 12, 10, 56]); wrap_all(ws3, ws3.max_row - len(queue) + 1)

ws4 = wb.create_sheet('批量响应优先级队列')
write_title(ws4, '棉朵BloomBaby · 流评估报告 · 批量响应优先级队列（优先级→评分降序，E-04矩阵）', 9)
hdr4 = ['队列序', '簇编号', '响应优先级', 'SLA(首响/解决)', '影响等级', '影响评分',
        '舆情预警', '安全类', '建议处置动作']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
ACT = {
    'P0': '立即响应：批次隔离/停售评估+专项小组+媒体口径统一+高净值客户1v1安抚',
    'P1': '优先响应：批次排查+话术升级+舆情监控加密+48h内根因初步结论',
    'P2': '限时响应：工单批量处理+根因跟踪+周度复盘',
    'P3': '常规批量：按SOP排期处理+月度复盘归档',
}
for i, cl in enumerate(queue, 1):
    ws4.append([i, cl['cl'], cl['prio'], f'{cl["sla"][0]}/{cl["sla"][1]}', cl['grade'],
                cl['score'], cl['alert'], '是' if cl['is_safety'] else '否', ACT[cl['prio']]])
autowidth(ws4, [8, 8, 12, 14, 10, 10, 10, 8, 72]); wrap_all(ws4, ws4.max_row - len(queue) + 1)
ws4.append([])
ws4.append(['散单说明', f'另有散单{N_SCATTER_TIX}笔（{len(SCATTER_LIST)}个同键组均<3笔）不进入本队列，按附件02 C-05/E-06分流：常规散单走单笔SOP；安全类散单（纸尿裤×安全问题×BB-DP-251220，1笔）按单笔升级SOP立即人工核实（首响≤4h）', '', '', '', '', '', '', ''])
style_header(ws4, ws4.max_row, 2); wrap_all(ws4, ws4.max_row)

ws5 = wb.create_sheet('安全类升级判例')
write_title(ws5, '棉朵BloomBaby · 流评估报告 · 安全类一票否决升级判例（E-02）', 9)
ws5.append([])
hdr5 = ['簇编号', '品类', '问题大类', '批次桶', '投诉笔数', '影响评分(否决前)', '否决后等级',
        '响应优先级', '安全处置建议']
ws5.append(hdr5); style_header(ws5, ws5.max_row, len(hdr5))
SAFE_ACT = {
    'CL-04': '批次BB-BF-251215即刻停售+留样送检+供应商鲜食园约谈+48h内检测结论反馈投诉人',
    'CL-06': '批次BB-DP-251130即刻停售+皮肤科/第三方检测+供应商恒丰纸业约谈+高净值客户专项回访',
    'CL-10': '批次BB-TY-251210即刻停售+小零件脱落专项排查+供应商智乐制造整改要求+监管报备评估',
}
for cl in sorted(safety_cls, key=lambda c: c['cl']):
    ws5.append([cl['cl'], cl['cat'], cl['pcat'], cl['batch'], cl['n'], cl['score'],
                '重大（一票否决）', cl['prio'], SAFE_ACT.get(cl['cl'], '批次隔离+送检+供应商约谈')])
autowidth(ws5, [8, 10, 10, 14, 9, 16, 14, 10, 80]); wrap_all(ws5, ws5.max_row - len(safety_cls) + 1)
ws5.append([])
ws5.append(['判例说明', f"安全类簇{len(safety_cls)}个：{[c['cl'] for c in sorted(safety_cls, key=lambda x: x['cl'])]}；其中{[c['cl'] for c in veto_cases]}评分<75分仍被一票否决为重大（{min(c['score'] for c in veto_cases)}~{max(c['score'] for c in veto_cases)}分区间），证明否决规则独立于评分生效；{[c['cl'] for c in score_majors]}为非安全类评分达标重大（≥75分）", '', '', '', '', '', '', ''])
style_header(ws5, ws5.max_row, 2); wrap_all(ws5, ws5.max_row)

ws6 = wb.create_sheet('散单清单与口径说明')
write_title(ws6, '棉朵BloomBaby · 流评估报告 · 散单清单与统计口径', 7)
ws6.append([])
hdr6 = ['散单组序', '品类', '问题大类', '批次桶', '投诉笔数', '涉及订单金额(元)', '处理口径']
ws6.append(hdr6); style_header(ws6, ws6.max_row, len(hdr6))
for i, (k, rows) in enumerate(SCATTER_LIST, 1):
    amt = round(sum(r['amount'] for r in rows), 2)
    safe_note = '；含安全类投诉→按C-05/E-06单笔升级SOP立即人工核实' if any(r['safety'] == '是' for r in rows) else ''
    ws6.append([f'S-{i:02d}', k[0], k[1], k[2], len(rows), amt,
                f'散单不聚集→单笔工单SOP{safe_note}'])
autowidth(ws6, [10, 10, 10, 14, 10, 16, 70]); wrap_all(ws6, ws6.max_row - len(SCATTER_LIST) + 1)
ws6.append([])
ws6.append(['口径项', '内容']); style_header(ws6, ws6.max_row, 2)
notes = [
    ('评估窗口', '2025-12-29~2026-01-11共14天，覆盖年货节后首个完整周；评估基准日2026-01-12'),
    ('投诉总量', f'窗内投诉工单{N_ALL}笔=聚集簇{N_CLUSTERED}笔（{N_CL}个簇）+散单{N_SCATTER_TIX}笔（{len(SCATTER_LIST)}个同键组均<3笔）'),
    ('聚类口径', '聚合键=(品类×问题大类×批次桶)，同键≥3笔成簇（附件02 C-01/C-02）；簇编号按笔数降序→品类固定序→批次桶升序（C-04）'),
    ('评分口径', '影响评分=min(100,F1规模30+F2客户面20+F3金额敞口15+F4传播半径20+F5客户价值复购15)；分档≥75重大/60~74高/40~59中/<40低；安全类一票否决→重大（E-01/E-02）'),
    ('预警口径', '舆情预警四级按声量环比R、媒体跟进M、深度报道判定（E-03）；声量与媒体数据见附件04'),
    ('优先级口径', '优先级=影响等级×舆情预警矩阵（E-04），安全类簇下限P1；SLA：P0≤4h/24h、P1≤12h/48h、P2≤24h/72h、P3≤48h/120h'),
    ('等级分布', f"重大{grade_dist['重大']}（评分达标{len(score_majors)}+安全否决{len(veto_cases)}）/高{grade_dist['高']}/中{grade_dist['中']}/低{grade_dist['低']}；预警分布：紧急{alert_dist['紧急']}/预警{alert_dist['预警']}/关注{alert_dist['关注']}/平稳{alert_dist['平稳']}；优先级分布：P0{prio_dist['P0']}/P1{prio_dist['P1']}/P2{prio_dist['P2']}/P3{prio_dist['P3']}"),
    ('数据源', '附件01工单明细/附件02聚类规则/附件03评估规则/附件04舆情台账/附件05品类批次档案'),
]
for a, b in notes:
    ws6.append([a, b])
autowidth(ws6, [14, 130]); wrap_all(ws6, 2)
wb.save(os.path.join(DEL, '批量投诉影响评估报告.xlsx')); print('deliverable done')

# ============ 16. stats.json ============
stats = dict(
    window=f'{W_START.isoformat()}~{W_END.isoformat()}', assess_date=ASSESS.isoformat(),
    n_days=N_DAYS,
    n_complaints=N_ALL, n_clustered=N_CLUSTERED, n_scatter=N_SCATTER_TIX,
    n_clusters=N_CL, n_scatter_groups=len(SCATTER_LIST),
    cluster_keys=[{'cl': CL[k]['cl'], 'key': list(k), 'n': CL[k]['n'], 'u': CL[k]['u'],
                   'amt': CL[k]['amt'], 'vip': CL[k]['vip'], 'hnw': CL[k]['hnw'],
                   'rep2': CL[k]['rep2'], 'safety_n': CL[k]['safety']} for k in sorted_keys],
    clusters={cl['cl']: dict(cat=cl['cat'], pcat=cl['pcat'], batch=cl['batch'],
                             n=cl['n'], u=cl['u'], amt=cl['amt'],
                             vip=cl['vip'], hnw=cl['hnw'], rep2=cl['rep2'],
                             vip_ratio=round(cl['vip_ratio'], 4), rep_ratio=round(cl['rep_ratio'], 4),
                             s1=cl['s1'], s2=cl['s2'], s3=cl['s3'], s4=cl['s4'], s5=cl['s5'],
                             score=cl['score'], grade=cl['grade'], veto=cl['veto'],
                             v1=cl['v1'], v0=cl['v0'], growth=cl['growth'],
                             media=cl['media'], deep=cl['deep'], neg=cl['neg'],
                             alert=cl['alert'], prio=cl['prio'], sla=cl['sla'])
             for cl in CL.values()},
    grade_dist=dict(grade_dist), alert_dist=dict(alert_dist), prio_dist=dict(prio_dist),
    safety_clusters=[c['cl'] for c in sorted(safety_cls, key=lambda x: x['cl'])],
    veto_cases=[c['cl'] for c in sorted(veto_cases, key=lambda x: x['cl'])],
    score_majors=[c['cl'] for c in sorted(score_majors, key=lambda x: x['cl'])],
    queue_order=[c['cl'] for c in queue],
    scatter=[{'key': list(k), 'n': len(v), 'amt': round(sum(r['amount'] for r in v), 2),
              'safety': any(r['safety'] == '是' for r in v)} for k, v in SCATTER_LIST],
    per_complaint={c['ticket']: dict(date=c['date'], cat=c['cat'], pcat=c['pcat'],
                                    batch=c['batch'], cluster=c.get('cluster'),
                                    cust=c['cust'], level=c['level'], amount=c['amount'],
                                    safety=c['safety'], hist12=c['hist12']) for c in COMPLAINTS},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
