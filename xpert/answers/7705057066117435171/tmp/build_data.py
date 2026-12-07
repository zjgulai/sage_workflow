#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057066117435171 · 零售产品需求与发布工作流/分析零售业务需求
场景：棉朵BloomBaby 评估「棉朵补给站」订阅自动续送服务，基准日2025-11-15。
4个服务候选方案，按附件05模型评分+G1~G4门槛判定。
生成 attachments(5份xlsx)+deliverables+tmp/derived.json，全部数字脚本实算。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave84_common as W
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
ASOF = '2025-11-15'
DATA_WIN = '2025-08-01~2025-10-31（90天）'
COMPANY = '棉朵BloomBaby'

# ============ SKU池（附件02）：7个适配候选 = W.SUB_CANDIDATES ============
# (code, cost, fba) —— 售价/名称/类目取自 W.SKU
COST_FBA = {'NB-DB01': (3.3, 0.6), 'NB-DB02': (4.1, 0.7), 'NB-Pull': (4.5, 0.7),
            'FW-80': (1.2, 0.3), 'BS-300': (2.7, 0.5), 'CM-50': (2.3, 0.4), 'MP-60': (3.5, 0.9)}
# (90天销量件, 购买用户, 复购率%, 复购周期天, 退货率%)
OPS = {'NB-DB01': (4200, 2100, 52, 38, 4.2), 'NB-DB02': (3100, 1650, 49, 40, 4.8),
       'NB-Pull': (2800, 1500, 46, 35, 5.5), 'FW-80': (5600, 2900, 61, 25, 3.5),
       'BS-300': (1900, 1100, 38, 55, 6.2), 'CM-50': (1500, 900, 33, 70, 7.8),
       'MP-60': (1300, 750, 24, 90, 8.5)}
POOL = W.SUB_CANDIDATES

def margin(p, cost, fba): return round((p - cost - fba) / p * 100, 1)
def sub_margin(p, cost, fba, disc):  # 满期折扣disc下毛利率
    np_ = p * (1 - disc)
    return round((np_ - cost - fba) / np_ * 100, 1)

# ============ 服务候选（附件05 sheet1） ============
# (code, 名称, SKU列表, 折扣, 目标渠道结构key, 客单说明)
CANDS = [
    ('SV-A', '纸尿裤安心包月', ['NB-DB01', 'NB-DB02', 'NB-Pull'], 0.15, 'diaper', '3款纸尿裤月度组合'),
    ('SV-B', '湿巾洗护补给包', ['FW-80', 'BS-300', 'CM-50'], 0.12, 'care', '湿巾+洗护+护肤组合'),
    ('SV-C', '全消耗品自选包', list(POOL), 0.15, 'all', '7个适配SKU自选阶梯折扣'),
    ('SV-D', '床笠季护订阅', ['MP-60'], 0.05, 'home', '单SKU季度续送'),
]

# ============ 客户声音（附件03） ============
# (主题, 类目标签, 工单量, 说明)
TICKETS = [
    ('断货/尺码焦虑', '纸尿裤', 54, '纸尿裤断货、尺码买不到'),
    ('买错规格/尺码', '纸尿裤', 38, '尺码/规格选错需退换'),
    ('纸尿裤定期送咨询', '纸尿裤', 32, '主动询问能否定期配送'),
    ('湿巾用量大囤货', '湿巾', 26, '湿巾消耗快希望定期补'),
    ('洗护"用完再买麻烦"', '洗护护肤', 22, '洗发沐浴用完需再下单'),
    ('护肤类复购咨询', '洗护护肤', 12, '护臀膏等护肤品复购'),
    ('床品换季更换提醒', '家居', 15, '床笠床品换季更换诉求'),
    ('订阅折扣/会员权益咨询', '通用', 20, '询问订阅折扣与权益'),
    ('订阅频次/取消咨询', '通用', 8, '担心发货频次不可控'),
    ('其他订阅相关', '通用', 2, '零散咨询'),
]
# 问卷意向%（n=1200，"若提供订阅自动续送且满期折扣≥10%，您会订阅的品类"多选）
SURVEY = {'纸尿裤': 58, '湿巾': 47, '洗护护肤': 33, '家居床品': 12, '玩具服饰': 5}
# 候选→需求类目映射（工单量按类目标签加总；SV-C=全部订阅相关工单）
CAND_TICKETS = {'SV-A': ['纸尿裤'], 'SV-B': ['湿巾', '洗护护肤'],
                'SV-C': ['纸尿裤', '湿巾', '洗护护肤', '家居', '通用'], 'SV-D': ['家居']}
CAND_SURVEY = {'SV-A': 58, 'SV-B': 45, 'SV-C': 62, 'SV-D': 12}  # 组合意向为调研给定值

# ============ 渠道订阅功能（附件04） ============
# (渠道, 功能支持度0-100, 权重, 说明)
CH_SUP = [('AMZ-US', 80, 0.30, 'Subscribe&Save 5%~15%阶梯折扣，品牌可申请加入'),
          ('AMZ-DE', 75, 0.15, '同SS机制，欧盟站折扣上限15%'),
          ('SF-US', 90, 0.15, 'Shopify+ReCharge插件，灵活定期购'),
          ('SF-EU', 85, 0.10, '同SF-US，需GDPR合规'),
          ('TT-US', 60, 0.15, '原生Subscribe按钮，平台抽佣约10%'),
          ('ML-MX', 30, 0.15, '无原生订阅，需自建提醒+复购链接')]
FEAT_SCORE = round(sum(s * w for _, s, w, _ in CH_SUP), 2)   # 70.75

# ============ 评估模型参数（附件05） ============
# S1需求强度30% = 0.4复购分+0.3工单分+0.3意向分
# S2经济可行30% = 0.5折后毛利分+0.3履约分+0.2退货分
# S3产品适配20% = 0.6周期适配分+0.4毛利空间分
# S4渠道运营20% = 0.6功能分+0.4规模分
W_DIM = {'S1': 0.30, 'S2': 0.30, 'S3': 0.20, 'S4': 0.20}
FULFILL_COST = 0.5          # 订阅履约附加成本 USD/单（渠道加权口径）
RET_SUB_RATIO = 0.7         # 订阅退货率=普通退货率×0.7

def eval_cand(code, name, skus, disc, tkey, note):
    n = len(skus)
    rep = sum(OPS[s][2] for s in skus) / n
    cyc = sum(OPS[s][3] for s in skus) / n
    ret = sum(OPS[s][4] for s in skus) / n
    m0 = sum(margin(W.SKU_PRICE_USD[s], *COST_FBA[s]) for s in skus) / n
    ms = sum(sub_margin(W.SKU_PRICE_USD[s], *COST_FBA[s], disc) for s in skus) / n
    aov = sum(W.SKU_PRICE_USD[s] for s in skus) / n
    vol = sum(OPS[s][0] for s in skus)
    # S1
    s1a = min(rep / 60 * 100, 100); s1b = min(sum(t[2] for t in TICKETS if t[1] in CAND_TICKETS[code]) / 150 * 100, 100)
    s1c = min(CAND_SURVEY[code] / 60 * 100, 100)
    S1 = round(0.4 * s1a + 0.3 * s1b + 0.3 * s1c, 2)
    # S2
    s2a = min(ms / 60 * 100, 100)
    s2b = max(0, 100 - (FULFILL_COST / aov * 100) * 6)
    s2c = 100 - ret * RET_SUB_RATIO * 5
    S2 = round(0.5 * s2a + 0.3 * s2b + 0.2 * s2c, 2)
    # S3
    s3a = 100 - max(0, cyc - 45) * 1.5
    s3b = min(m0 / 65 * 100, 100)
    S3 = round(0.6 * s3a + 0.4 * s3b, 2)
    # S4
    s4a = FEAT_SCORE; s4b = min(vol / 10000 * 100, 100)
    S4 = round(0.6 * s4a + 0.4 * s4b, 2)
    score = round(W_DIM['S1'] * S1 + W_DIM['S2'] * S2 + W_DIM['S3'] * S3 + W_DIM['S4'] * S4, 2)
    # 门槛
    g1 = score >= 60
    g2 = ms >= 20
    elig = [s for s in skus if s in POOL]
    g3 = len(elig) >= 2 and cyc <= 60
    g4 = any(s >= 70 for _, s, _, _ in CH_SUP)
    gates = {'G1': g1, 'G2': g2, 'G3': g3, 'G4': g4}
    passed = all(gates.values())
    return dict(code=code, name=name, skus=skus, disc=disc, n=n, rep=round(rep, 1), cyc=round(cyc, 1),
                ret=round(ret, 1), m0=round(m0, 1), ms=round(ms, 1), aov=round(aov, 2), vol=vol,
                tickets=sum(t[2] for t in TICKETS if t[1] in CAND_TICKETS[code]),
                survey=CAND_SURVEY[code], s1a=round(s1a, 2), s1b=round(s1b, 2), s1c=round(s1c, 2),
                S1=S1, s2a=round(s2a, 2), s2b=round(s2b, 2), s2c=round(s2c, 2), S2=S2,
                s3a=round(s3a, 2), s3b=round(s3b, 2), S3=S3, s4a=s4a, s4b=round(s4b, 2), S4=S4,
                score=score, gates=gates, passed=passed, elig=len(elig))

RES = {c[0]: eval_cand(*c) for c in CANDS}
RANK = sorted(RES.values(), key=lambda x: -x['score'])
TOP = [r['code'] for r in RANK if r['passed']]

json.dump({'asof': ASOF, 'res': RES, 'rank': [r['code'] for r in RANK], 'top': TOP,
           'feat_score': FEAT_SCORE, 'tickets': TICKETS, 'survey': SURVEY,
           'pool': POOL, 'ops': OPS, 'cost_fba': COST_FBA},
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 竞品扫描 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '竞品订阅扫描'
hdr = ['竞品/平台', '订阅机制', '折扣力度', '覆盖品类', '北美母婴渗透率估计', '对本品牌启示']
data = [
    ['Amazon Subscribe&Save', '按配送频次自动续送，5%~15%阶梯折扣', '首单5%/满5件15%', '母婴快消（纸尿裤/湿巾/护理）', '~12%（北美母婴买家）', '最大竞品；品牌ASIN可申请加入SS目录'],
    ['天猫国际"订阅"频道', '平台订阅频道，按月/季配送', '95~98折', '奶粉/纸尿裤/洗护', '~8%（天猫国际用户）', '国内渠道可对标；需入驻频道'],
    ['北美母婴连锁店订阅卡', '门店+电商订阅卡，积分+折扣', '8~12%', '洗护/喂养耗材', '~15%（连锁会员）', '线下合作店可联动'],
    ['Shopify独立站(ReCharge类)', '自建定期购插件，灵活SKU组合', '5~20%自定义', '全品类自选', '~3%（独立站访客）', '自有渠道可控性最高'],
    ['TikTok Shop US Subscribe', '短视频挂原生订阅按钮', '达人定价', '达人推荐品类', '渗透早期', '适合达人带货场景'],
    ['Mercado Libre MX', '无原生订阅', '—', '—', '—', '需自建复购提醒'],
]
style_sheet(ws, hdr, data, [24, 34, 18, 22, 24, 40],
 f'{COMPANY} · 附件01 订阅服务竞品扫描（基准日{ASOF}）',
 notes=['口径：渗透率为行业调研估计值，仅作需求强度参考；本品牌各渠道订阅功能支持度见附件04。'])
wb.save(os.path.join(ATT, '附件01_订阅服务竞品扫描.xlsx'))

# ============ 附件02 SKU经营数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '适配SKU经营数据'
hdr = ['SKU编码', '商品名称', '类目', '售价USD', '成本USD', 'FBA头程USD', '当前毛利率%', '90天销量件', '购买用户', '复购率%', '复购周期天', '退货率%']
data = []
for s in POOL:
    nm = W.SKU[s][0]; cat1 = W.SKU[s][3]; cat2 = W.SKU[s][4]; p = W.SKU_PRICE_USD[s]
    c, f = COST_FBA[s]; o = OPS[s]
    data.append([s, nm, f'{cat1}/{cat2}', p, c, f, margin(p, c, f), o[0], o[1], o[2], o[3], o[4]])
style_sheet(ws, hdr, data, [10, 20, 14, 10, 10, 12, 11, 11, 10, 9, 11, 9],
 f'{COMPANY} · 附件02 消耗品SKU经营数据（{DATA_WIN}，基准日{ASOF}）',
 notes=[f'口径：①数据窗口={DATA_WIN}；②毛利率=(售价-成本-FBA头程)/售价；③复购率=90天内≥2次购买用户/购买用户；④复购周期=同用户相邻两单平均天数；⑤退货率=退货件数/销量件数；⑥适配池=W.SUB_CANDIDATES共{len(POOL)}个复购周期≤90天SKU。'])
ws2 = wb.create_sheet('非适配SKU')
hdr2 = ['SKU编码', '商品名称', '不适配原因']
data2 = [[k, W.SKU_NAME[k], v] for k, v in W.SUB_INELIGIBLE_REASON.items()]
style_sheet(ws2, hdr2, data2, [10, 20, 80], '非适配SKU及原因（周期>60天或非消耗品）')
wb.save(os.path.join(ATT, '附件02_消耗品SKU经营数据.xlsx'))

# ============ 附件03 客户订阅意向 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '工单主题'
hdr = ['主题编号', '工单主题', '类目标签', '90天工单量', '说明']
data = [[f'T{i+1:02d}'] + list(t) for i, t in enumerate(TICKETS)]
style_sheet(ws, hdr, data, [9, 26, 12, 11, 40],
 f'{COMPANY} · 附件03 客户订阅意向数据——客服工单（{DATA_WIN}）',
 notes=['口径：工单=客服系统90天内与订阅/续订/复购/断货/囤货相关工单（已去重）；类目标签用于候选方案工单量归集。'])
ws2 = wb.create_sheet('问卷结果')
hdr2 = ['调研题', '口径', '结果']
data2 = [
    ['Q1 样本', '近90天有购买记录用户抽样', '有效样本n=1200'],
    ['Q2 订阅意向', '"若提供订阅自动续送且满期折扣≥10%，您会订阅的品类"（多选）', '；'.join(f'{k}{v}%' for k, v in SURVEY.items())],
    ['Q3 价格敏感度', '可接受的满期折扣', '10%~15%占71%，>15%占18%，<10%占11%'],
    ['Q4 频次偏好', '期望配送频次', '按月52%/双周31%/按季17%'],
]
style_sheet(ws2, hdr2, data2, [16, 56, 60], '订阅意向问卷（n=1200）')
wb.save(os.path.join(ATT, '附件03_客户订阅意向数据.xlsx'))

# ============ 附件04 权益与渠道 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '折扣与权益'
hdr = ['权益项', '口径', '数值']
data = [
    ['阶梯折扣', '按连续订阅期数递增：第1期5%/第2期10%/第3期起15%', '满期折扣上限15%'],
    ['最低折扣承诺', '所有候选满期折扣不得低于12%', '评估按候选折扣率执行'],
    ['履约附加成本', '订阅单拣货包装附加成本（渠道加权）', f'{FULFILL_COST} USD/单'],
    ['退货率口径', '订阅退货率=普通退货率×0.7（自动续送降低冲动退货）', f'系数{RET_SUB_RATIO}'],
    ['会员权益', '订阅用户享免运费（SF渠道）+优先发货+专属客服通道', '—'],
    ['取消政策', '随时取消，下期不再扣款；已发货订单正常履约', '—'],
]
style_sheet(ws, hdr, data, [18, 70, 30],
 f'{COMPANY} · 附件04 订阅权益与定价模型（基准日{ASOF}）',
 notes=['口径：折扣率为对售价的折扣；评估一律按"满期折扣"（最保守情形）测算毛利率。'])
ws2 = wb.create_sheet('渠道功能支持')
hdr2 = ['渠道', '订阅功能支持度(0-100)', '渠道权重', '说明']
data2 = [[c, s, w, d] for c, s, w, d in CH_SUP]
style_sheet(ws2, hdr2, data2, [10, 20, 10, 60],
 '渠道订阅功能支持度与权重',
 notes=[f'口径：权重为跨境快消渠道GMV结构权重（合计1.00）；功能分=Σ(支持度×权重)={FEAT_SCORE}。'])
wb.save(os.path.join(ATT, '附件04_订阅权益与定价模型.xlsx'))

# ============ 附件05 评估模型+候选池 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '候选方案'
hdr = ['候选编号', '方案名称', 'SKU组合', 'SKU数', '满期折扣', '复购周期定位', '说明']
data = [[c[0], c[1], '、'.join(W.SKU_NAME[s] for s in c[2]), len(c[2]), f'{c[3]*100:.0f}%',
         {'diaper': '月付', 'care': '月付', 'all': '自选月付', 'home': '季付'}[c[4]], c[5]] for c in CANDS]
style_sheet(ws, hdr, data, [9, 18, 52, 8, 10, 14, 30],
 f'{COMPANY} · 附件05 需求评估模型——服务候选池（基准日{ASOF}）',
 notes=['口径：SKU组合限附件02适配池；SV-D含非典型消耗SKU（复购周期90天）作边界案例。'])
ws2 = wb.create_sheet('评估模型')
hdr2 = ['维度', '权重', '构成', '公式']
data2 = [
    ['S1 需求强度', '30%', '复购分40%+工单分30%+意向分30%', '复购分=min(类SKU复购率均值/60×100,100)；工单分=min(类目工单量/150×100,100)；意向分=min(问卷意向%/60×100,100)'],
    ['S2 经济可行性', '30%', '折后毛利分50%+履约分30%+退货分20%', '折后毛利分=min(满期折扣后毛利率均值/60×100,100)；履约分=max(0,100-履约成本占客单比%×6)；退货分=100-订阅退货率%×5'],
    ['S3 产品适配', '20%', '周期适配分60%+毛利空间分40%', '周期适配分=100-max(0,平均复购周期-45)×1.5；毛利空间分=min(当前毛利率均值/65×100,100)'],
    ['S4 渠道运营可行', '20%', '功能分60%+规模分40%', '功能分=Σ(渠道支持度×权重)=70.75；规模分=min(类SKU 90天销量合计/10000×100,100)'],
    ['综合分', '100%', 'S1×30%+S2×30%+S3×20%+S4×20%', '—'],
]
style_sheet(ws2, hdr2, data2, [16, 8, 30, 100], '评估模型公式（全部输入见附件02/03/04）')
ws3 = wb.create_sheet('门槛')
hdr3 = ['门槛', '规则', '判定']
data3 = [
    ['G1 综合分', '综合分≥60', '低于60不通过'],
    ['G2 经济性', '满期折扣后毛利率均值≥20%', '低于20%不通过（折扣侵蚀利润）'],
    ['G3 产品适配', '适配池内SKU≥2个且平均复购周期≤60天', 'SKU不足或周期过长不通过'],
    ['G4 渠道可行', '至少1个渠道订阅功能支持度≥70', '无渠道承载则不通过'],
]
style_sheet(ws3, hdr3, data3, [10, 50, 40], '立项门槛 G1~G4',
 notes=['口径：通过=G1~G4全部满足；任一不满足即落选并记录原因。'])
wb.save(os.path.join(ATT, '附件05_需求评估模型.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '候选评分明细'
hdr = ['候选', '方案', 'SKU数', 'S1需求强度', 'S2经济可行', 'S3产品适配', 'S4渠道运营', '综合分', 'G1', 'G2', 'G3', 'G4', '结论']
data = [[r['code'], r['name'], r['n'], r['S1'], r['S2'], r['S3'], r['S4'], r['score'],
         '✓' if r['gates']['G1'] else '✗', '✓' if r['gates']['G2'] else '✗',
         '✓' if r['gates']['G3'] else '✗', '✓' if r['gates']['G4'] else '✗',
         '通过' if r['passed'] else '不通过'] for r in RANK]
style_sheet(ws, hdr, data, [8, 18, 7, 11, 11, 11, 12, 9, 6, 6, 6, 6, 9],
 f'{COMPANY} · 订阅服务业务需求分析——候选评分明细（基准日{ASOF}）',
 notes=['口径：综合分=0.3S1+0.3S2+0.2S3+0.2S4；门槛G1~G4见"口径说明"；数据窗口90天。'])

ws2 = wb.create_sheet('SKU适配与经济性')
hdr2 = ['候选', 'SKU', '复购率%', '复购周期天', '90天销量', '当前毛利率%', '满期折扣后毛利率%', '折扣率']
data2 = []
for r in RANK:
    for s in r['skus']:
        nm = W.SKU_NAME[s]; o = OPS[s]
        data2.append([r['code'], f'{s} {nm}', o[2], o[3], o[0], margin(W.SKU_PRICE_USD[s], *COST_FBA[s]),
                      sub_margin(W.SKU_PRICE_USD[s], *COST_FBA[s], r['disc']), f"{r['disc']*100:.0f}%"])
style_sheet(ws2, hdr2, data2, [8, 30, 9, 11, 10, 12, 16, 9], 'SKU级适配与折扣后毛利率测算')

ws3 = wb.create_sheet('需求证据汇总')
hdr3 = ['候选', '90天相关工单', '问卷意向%', '竞品参照', '核心证据']
data3 = []
for r in RANK:
    evid = {'SV-A': '纸尿裤断货54+买错尺码38+定期送咨询32=124单；问卷纸尿裤意向58%',
            'SV-B': '湿巾囤货26+洗护麻烦22+护肤复购12=60单；组合意向45%',
            'SV-C': '全部订阅相关工单229单；"至少订阅1类"意向62%',
            'SV-D': '床品换季提醒15单；家居床品意向12%'}[r['code']]
    comp = {'SV-A': 'Amazon SS已覆盖纸尿裤快消', 'SV-B': '连锁店洗护订阅渗透~15%',
            'SV-C': 'SS+独立站插件可覆盖全消耗', 'SV-D': '无直接竞品订阅床笠'}[r['code']]
    data3.append([r['code'], r['tickets'], r['survey'], comp, evid])
style_sheet(ws3, hdr3, data3, [8, 14, 11, 34, 70], '需求证据汇总')

ws4 = wb.create_sheet('立项结论与服务声明')
hdr4 = ['排序', '候选', '综合分', '立项结论', '服务需求声明']
decls = {
 'SV-C': ['①为7个适配消耗SKU提供自选订阅，覆盖纸尿裤/湿巾/洗护/护肤全消耗场景；②阶梯折扣5%/10%/15%匹配问卷71%用户可接受10%~15%区间；③优先在SF-US/SF-EU以ReCharge插件首发，AMZ-US同步申请SS目录。'],
 'SV-A': ['①纸尿裤三款月度组合直击断货54单+尺码焦虑38单痛点；②复购率均值49%、周期37.7天，订阅可锁定高频复购；③建议作为SV-C细分首发场景同步上线。'],
 'SV-B': ['①湿巾洗护护肤组合需求真实但工单量60单、意向45%低于SV-A/C；②客单均价7.23 USD履约成本占比最高（6.9%），S2履约分58.5为短板；③列为二期扩展，不首发。'],
}
rows4 = []
i = 1
for r in RANK:
    if r['passed']:
        concl = '立项-首推' if r['code'] == TOP[0] else '立项'
        dec = '；'.join(decls.get(r['code'], ['进入需求声明阶段']))
    else:
        concl = '不立项'
        fails = '；'.join([f"{k}不满足" for k, v in r['gates'].items() if not v])
        dec = f"落选：{fails}；综合分{r['score']}<60；MP-60复购周期90天>60天、适配SKU=1<2；家居床品意向仅12%。"
    rows4.append([i, f"{r['code']} {r['name']}", r['score'], concl, dec])
    i += 1
style_sheet(ws4, hdr4, rows4, [6, 24, 9, 10, 110], '立项结论与服务需求声明（按综合分排序）')

ws5 = wb.create_sheet('口径说明')
hdr5 = ['项目', '口径']
data5 = [
    ['数据窗口', DATA_WIN],
    ['适配池', f"W.SUB_CANDIDATES共{len(POOL)}个SKU；非适配SKU原因见附件02"],
    ['评分模型', 'S1需求30%/S2经济30%/S3适配20%/S4渠道20%；公式见附件05'],
    ['门槛', 'G1综合≥60/G2折后毛利≥20%/G3适配SKU≥2且周期≤60天/G4有渠道支持≥70'],
    ['折扣口径', '评估按满期折扣（SV-A/C=15%、SV-B=12%、SV-D=5%）；履约成本0.5USD/单；订阅退货率=普通×0.7'],
    ['结论', f"通过={ '、'.join(TOP) }；SV-D不通过（综合{RES['SV-D']['score']}<60且G3不满足）"],
]
style_sheet(ws5, hdr5, data5, [14, 110], '口径说明')
wb.save(os.path.join(DEL, '订阅服务业务需求分析报告.xlsx'))

print('feat_score:', FEAT_SCORE)
for r in RANK:
    print(f"{r['code']} {r['name']}: S1={r['S1']} S2={r['S2']} S3={r['S3']} S4={r['S4']} score={r['score']} gates={r['gates']} -> {'PASS' if r['passed'] else 'FAIL'}")
print('TOP:', TOP)
