#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037470616604457 定义目标新客人群（P1 meta_hit=true）
# 场景：棉朵BloomBaby跨境奶粉Q4拉新；海外华人家庭画像（国家×语言×购买力×复购周期）。
import json
import os
import sys
from collections import Counter, OrderedDict

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

BRAND = '棉朵BloomBaby'
CAMPAIGN = '跨境奶粉Q4拉新'
DECISION_DATE = '2026-11-20'
LAUNCH_DATE = '2026-12-01'
BUDGET_USD = 440000
TARGET_NEW = 2400
CNY_PER_USD = 6.95


def r1(x):
    return round(x + 1e-9, 1)


def r2(x):
    return round(x + 1e-9, 2)


def pct1(a, b):
    return round(a / b * 100 + 1e-9, 1)


def fill_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)


def kv_sheet(ws, title, rows):
    fill_sheet(ws, title, ['项目', '内容'], rows, [22, 128])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


# ============ 人群池（附件01） ============
POOLS = [
    OrderedDict([('code', 'P1'), ('name', '北美华人母婴社群池（美加）'), ('countries', '美国/加拿大'),
                 ('langs', '简体中文'), ('source', '品牌自有社群+授权导入北美母婴论坛与微信群数据'),
                 ('compliance', '自有授权，合规可用'), ('size', 47000), ('covers', ['G1', 'G5'])]),
    OrderedDict([('code', 'P2'), ('name', '大洋洲华人社群池（澳新）'), ('countries', '澳大利亚/新西兰'),
                 ('langs', '简体中文'), ('source', '品牌自有+澳洲华人超市合作导入'),
                 ('compliance', '自有授权，合规可用'), ('size', 18500), ('covers', ['G2'])]),
    OrderedDict([('code', 'P3'), ('name', '英国华人社群池'), ('countries', '英国'),
                 ('langs', '简体中文'), ('source', '品牌自有+英国华人论坛授权导入'),
                 ('compliance', '自有授权，合规可用'), ('size', 15200), ('covers', ['G3'])]),
    OrderedDict([('code', 'P4'), ('name', '东南亚华人社群池（新马）'), ('countries', '新加坡/马来西亚'),
                 ('langs', '繁体中文为主+简体中文'), ('source', '品牌自有+本地母婴店合作导入'),
                 ('compliance', '自有授权，合规可用'), ('size', 24000), ('covers', ['G4'])]),
    OrderedDict([('code', 'P5'), ('name', '东亚留学生华人社群池（日韩）'), ('countries', '日本/韩国'),
                 ('langs', '简体中文（韩文界面）'), ('source', '第三方爬虫采集+本地代购群转售'),
                 ('compliance', '法务确认中，Q4冻结'), ('size', 12800), ('covers', ['G6'])]),
    OrderedDict([('code', 'P6'), ('name', '英文界面华裔二代社群池'), ('countries', '北美'),
                 ('langs', '英文'), ('source', 'Facebook/Instagram公开社群API合规导入'),
                 ('compliance', '平台API合规导入，合规可用'), ('size', 31000), ('covers', ['G7'])]),
    OrderedDict([('code', 'P7'), ('name', '欧洲华人社群池（德法）'), ('countries', '德国/法国'),
                 ('langs', '简体中文'), ('source', '品牌自有+欧洲华人论坛授权导入'),
                 ('compliance', '自有授权，合规可用'), ('size', 9800), ('covers', ['G8'])]),
    OrderedDict([('code', 'P8'), ('name', '自有私域跨境老客池'), ('countries', '全球'),
                 ('langs', '简体中文'), ('source', '自有跨境电商订单+邮件订阅'),
                 ('compliance', '自有数据，合规可用'), ('size', 7200), ('covers', ['G10'])]),
    OrderedDict([('code', 'P9'), ('name', '第三方DMP泛母婴数据池'), ('countries', '东南亚'),
                 ('langs', '马来语/英文混合'), ('source', '第三方DMP数据采购'),
                 ('compliance', '法务确认中，Q4冻结'), ('size', 42000), ('covers', ['G9'])]),
]
POOL_BY_CODE = {p['code']: p for p in POOLS}
POOL_TOTAL = sum(p['size'] for p in POOLS)

# ============ 候选人群（附件02） ============
# 字段: code/name/pool/country/lang/age_stage/rep_cycle/power/channel/behavior/
#       size/cov%/fit/conv%/cost$/rep12m%/note
GROUPS = [
    OrderedDict([('code', 'G1'), ('name', '北美简中准妈妈（孕晚期~3月龄）'), ('pool', 'P1'),
                 ('country', '美国/加拿大'), ('lang', '简体中文'), ('age_stage', '孕晚期~3月龄'),
                 ('rep_cycle', '约25~30天'), ('power', '高'),
                 ('channel', '北美母婴论坛+微信群+小红书北美群'),
                 ('behavior', '晚间活跃/跨境搜货/关注日期与奶源产地'),
                 ('size', 26000), ('cov', 55.0), ('fit', 92), ('conv', 4.2), ('cost', 6.8), ('rep', 38),
                 ('note', 'T1主攻候选')]),
    OrderedDict([('code', 'G2'), ('name', '澳新简中新生儿家庭（0-6月龄）'), ('pool', 'P2'),
                 ('country', '澳大利亚/新西兰'), ('lang', '简体中文'), ('age_stage', '0-6月龄'),
                 ('rep_cycle', '约30天'), ('power', '高'),
                 ('channel', '澳洲华人超市+本地母婴社群'),
                 ('behavior', '月子期高频问答/线下门店导流/对清关时效敏感'),
                 ('size', 18500), ('cov', 60.0), ('fit', 88), ('conv', 4.6), ('cost', 7.5), ('rep', 42),
                 ('note', 'T1主攻候选')]),
    OrderedDict([('code', 'G3'), ('name', '英国简中辅食期家庭（6-18月龄）'), ('pool', 'P3'),
                 ('country', '英国'), ('lang', '简体中文'), ('age_stage', '6-18月龄'),
                 ('rep_cycle', '约40天'), ('power', '中高'),
                 ('channel', '英国华人论坛+线下华人超市'),
                 ('behavior', '辅食搜索/比价/英国本地发货偏好'),
                 ('size', 15200), ('cov', 58.0), ('fit', 86), ('conv', 3.9), ('cost', 8.2), ('rep', 36),
                 ('note', 'T2培育候选')]),
    OrderedDict([('code', 'G4'), ('name', '东南亚新马繁中家庭（0-12月龄）'), ('pool', 'P4'),
                 ('country', '新加坡/马来西亚'), ('lang', '繁体中文为主'), ('age_stage', '0-12月龄'),
                 ('rep_cycle', '约35天'), ('power', '中'),
                 ('channel', '本地母婴店+FB社群'),
                 ('behavior', '价格敏感/直播带货转化高/偏好小规格高频'),
                 ('size', 24000), ('cov', 62.0), ('fit', 80), ('conv', 3.5), ('cost', 4.8), ('rep', 30),
                 ('note', 'T1主攻候选')]),
    OrderedDict([('code', 'G5'), ('name', '北美二胎多孩家庭（1-3岁段）'), ('pool', 'P1'),
                 ('country', '美国/加拿大'), ('lang', '简体中文'), ('age_stage', '1-3岁'),
                 ('rep_cycle', '约60天'), ('power', '高'),
                 ('channel', '小红书+家长群'),
                 ('behavior', '兄妹同购/大包装偏好/口味切换敏感'),
                 ('size', 21000), ('cov', 50.0), ('fit', 88), ('conv', 5.0), ('cost', 8.0), ('rep', 36),
                 ('note', 'T1主攻候选')]),
    OrderedDict([('code', 'G6'), ('name', '日韩华人留学生家庭'), ('pool', 'P5'),
                 ('country', '日本/韩国'), ('lang', '简体中文（韩文界面）'), ('age_stage', '0-24月龄'),
                 ('rep_cycle', '约45天'), ('power', '中'),
                 ('channel', '留学生社群+本地代购群'),
                 ('behavior', '小规格高频/代购比价/对汇率敏感'),
                 ('size', 12800), ('cov', 45.0), ('fit', 84), ('conv', 3.6), ('cost', 9.8), ('rep', 34),
                 ('note', 'T2培育候选；数据合规待确认')]),
    OrderedDict([('code', 'G7'), ('name', '英文界面华裔二代妈妈'), ('pool', 'P6'),
                 ('country', '北美'), ('lang', '英文'), ('age_stage', '0-36月龄'),
                 ('rep_cycle', '约45天'), ('power', '中高'),
                 ('channel', 'Facebook/Instagram母婴社群'),
                 ('behavior', '英语内容消费/本地品牌对比/需英文素材'),
                 ('size', 31000), ('cov', 52.0), ('fit', 68), ('conv', 2.2), ('cost', 10.8), ('rep', 28),
                 ('note', 'T3观察候选')]),
    OrderedDict([('code', 'G8'), ('name', '欧洲德法简中家庭'), ('pool', 'P7'),
                 ('country', '德国/法国'), ('lang', '简体中文'), ('age_stage', '0-24月龄'),
                 ('rep_cycle', '约45天'), ('power', '中高'),
                 ('channel', '欧洲华人论坛+微信群'),
                 ('behavior', '清关时效敏感/保税仓偏好/GDPR数据要求高'),
                 ('size', 9800), ('cov', 48.0), ('fit', 80), ('conv', 3.4), ('cost', 9.5), ('rep', 36),
                 ('note', 'T2培育候选')]),
    OrderedDict([('code', 'G9'), ('name', '第三方DMP东南亚泛母婴人群'), ('pool', 'P9'),
                 ('country', '东南亚'), ('lang', '马来语/英文混合'), ('age_stage', '泛母婴'),
                 ('rep_cycle', '不适用'), ('power', '低中'),
                 ('channel', '第三方DMP投放'),
                 ('behavior', '非华人特化/泛母婴标签/语言碎片化'),
                 ('size', 42000), ('cov', 40.0), ('fit', 55), ('conv', 1.6), ('cost', 6.2), ('rep', 18),
                 ('note', 'T3观察候选；数据合规待确认')]),
    OrderedDict([('code', 'G10'), ('name', '自有私域跨境老客复购唤醒'), ('pool', 'P8'),
                 ('country', '全球'), ('lang', '简体中文'), ('age_stage', '已购0-36月龄'),
                 ('rep_cycle', '按复购节点触发'), ('power', '高'),
                 ('channel', '私域+邮件'),
                 ('behavior', '历史购买记录/复购节点提醒/高响应'),
                 ('size', 7200), ('cov', 85.0), ('fit', 90), ('conv', 9.5), ('cost', 2.4), ('rep', 55),
                 ('note', '已购老客复购唤醒，属生命周期域非新客')]),
]
GROUP_BY_CODE = {g['code']: g for g in GROUPS}
SCORED = [g for g in GROUPS if g['code'] != 'G10']
EXCLUDED = [g for g in GROUPS if g['code'] == 'G10']


# ============ 评分模型（附件03 SG-01~10） ============
def sub_scores(g):
    scale = min(g['size'] / 30000, 1) * 100
    conv_s = min(g['conv'] / 4.0, 1) * 100
    cost_s = max(0.0, min((14 - g['cost']) / 14, 1)) * 100
    rep_s = min(g['rep'] / 40, 1) * 100
    return OrderedDict([('规模分', r1(scale)), ('转化分', r1(conv_s)),
                        ('成本分', r1(cost_s)), ('复购周期分', r1(rep_s))])


def total_score(g):
    s = sub_scores(g)
    return r1(0.30 * g['fit'] + 0.20 * s['规模分'] + 0.25 * s['转化分']
              + 0.15 * s['成本分'] + 0.10 * s['复购周期分'])


def tier(g):
    score = total_score(g)
    if score >= 78 and g['conv'] >= 3.5 and g['cost'] <= 10.0 and g['size'] >= 10000:
        return 'T1主攻'
    if score >= 65 and g['size'] >= 6000:
        return 'T2培育'
    return 'T3观察'


def frozen(g):
    return '冻结' in POOL_BY_CODE[g['pool']]['compliance']


for g in SCORED:
    g['subs'] = sub_scores(g)
    g['score'] = total_score(g)
    g['tier'] = tier(g)
    g['frozen'] = frozen(g)
    g['reach'] = round(g['size'] * g['cov'] / 100)
    g['new'] = round(g['reach'] * g['conv'] / 100)
    g['cost_total'] = round(g['reach'] * g['cost'])
    g['cac'] = r2(g['cost_total'] / g['new']) if g['new'] else None

for g in EXCLUDED:
    g['subs'] = None
    g['score'] = None
    g['tier'] = '排除'
    g['frozen'] = False
    g['reach'] = None
    g['new'] = None
    g['cost_total'] = None
    g['cac'] = None

T1 = [g for g in SCORED if g['tier'] == 'T1主攻']
T2 = [g for g in SCORED if g['tier'] == 'T2培育']
T3 = [g for g in SCORED if g['tier'] == 'T3观察']
TIER_COUNT = Counter(g['tier'] for g in GROUPS)
FROZEN_GROUPS = [g for g in SCORED if g['frozen']]

# ============ 触达测算与Q4计划（SG-10/TG） ============
def plan_build():
    plan, deferred = [], []
    remaining = BUDGET_USD
    # T1全量（按得分降序展示），T2合规可用按得分降序纳入
    t1_sorted = sorted(T1, key=lambda x: -x['score'])
    t2_usable = sorted([g for g in T2 if not g['frozen']], key=lambda x: -x['score'])
    for g in t1_sorted + t2_usable:
        if g['cost_total'] <= remaining:
            plan.append(g)
            remaining -= g['cost_total']
        else:
            deferred.append(g)
    return plan, deferred, remaining


PLAN, DEFERRED, BUDGET_LEFT = plan_build()
PLAN_REACH = sum(g['reach'] for g in PLAN)
PLAN_NEW = sum(g['new'] for g in PLAN)
PLAN_COST = sum(g['cost_total'] for g in PLAN)
PLAN_CAC = r2(PLAN_COST / PLAN_NEW)
PLAN_CNY = round(PLAN_COST * CNY_PER_USD)
DEFERRED_COST_NEED = DEFERRED[0]['cost_total'] if DEFERRED else 0
DEFERRED_EXTRA = DEFERRED_COST_NEED - BUDGET_LEFT if DEFERRED else 0

# ============ 断言 ============
assert len(GROUPS) == 10 and len(SCORED) == 9 and len(EXCLUDED) == 1
assert [g['code'] for g in T1] == ['G1', 'G2', 'G4', 'G5'] or set(g['code'] for g in T1) == {'G1', 'G2', 'G4', 'G5'}
assert set(g['code'] for g in T1) == {'G1', 'G2', 'G4', 'G5'}
assert set(g['code'] for g in T2) == {'G3', 'G6', 'G8'}
assert set(g['code'] for g in T3) == {'G7', 'G9'}
assert GROUP_BY_CODE['G10']['tier'] == '排除' and GROUP_BY_CODE['G10']['score'] is None
score_map = {g['code']: g['score'] for g in SCORED}
assert score_map == {'G1': 87.2, 'G2': 80.7, 'G3': 75.5, 'G4': 79.2, 'G5': 80.8,
                     'G6': 69.2, 'G7': 64.6, 'G8': 65.6, 'G9': 59.4}, score_map
assert set(g['code'] for g in FROZEN_GROUPS) == {'G6', 'G9'}
meas = {g['code']: (g['reach'], g['new'], g['cost_total'], g['cac']) for g in SCORED}
assert meas['G1'] == (14300, 601, 97240, 161.80)
assert meas['G3'] == (8816, 344, 72291, 210.15)
assert meas['G4'] == (14880, 521, 71424, 137.09)
assert meas['G8'] == (4704, 160, 44688, 279.30)
assert meas['G6'] == (5760, 207, 56448, 272.70)
assert [g['code'] for g in PLAN] == ['G1', 'G5', 'G2', 'G4', 'G3']
assert [g['code'] for g in DEFERRED] == ['G8']
assert PLAN_COST == 408205 and PLAN_NEW == 2502 and BUDGET_LEFT == 31795
assert PLAN_CAC == 163.15 and DEFERRED_EXTRA == 12893
assert POOL_TOTAL == 207500
assert TIER_COUNT['T1主攻'] == 4 and TIER_COUNT['T2培育'] == 3 and TIER_COUNT['T3观察'] == 2 and TIER_COUNT['排除'] == 1

# ============ 附件01 人群池来源与数据字典 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '人群池清单'
rows = [(p['code'], p['name'], p['countries'], p['langs'], p['source'], p['compliance'], p['size'],
         '/'.join(p['covers']), '冻结' if '冻结' in p['compliance'] else '可用') for p in POOLS]
rows.append(('合计', '-', '-', '-', '-', '-', POOL_TOTAL, '-', '-'))
fill_sheet(ws, f'{BRAND} · {CAMPAIGN}人群池来源清单（基准日{DECISION_DATE}）',
           ['池编码', '池名称', '覆盖国家/区域', '语言覆盖', '数据来源与授权', '合规状态', '池规模(人)', '覆盖候选人群', 'Q4可用性'],
           rows, [8, 30, 20, 22, 52, 22, 12, 14, 10])
ws = wb.create_sheet('数据字典')
fill_sheet(ws, '人群池与候选人群数据字典',
           ['字段', '口径说明', '单位', '数据来源'],
           [('池规模', '去重后可识别人数，同一自然人跨池不重复计数', '人', '各数据池导入台账'),
            ('覆盖率', '合规可触达人数/池规模，用于触达测算', '%', '渠道可触达回执'),
            ('人群适配度', '0~100专家评估分，衡量人群与跨境奶粉品类/品牌匹配度', '分', '增长团队评审'),
            ('首购转化率', '可触达人群中完成首单购买的比例（拉新口径）', '%', '历史campaign回执'),
            ('单触达成本', '每触达1人的平均成本，含素材/投放/渠道费', 'USD/人', '渠道报价与历史成本'),
            ('12个月预期复购率', '首购后12个月内再次购买的预期比例', '%', '历史复购曲线外推'),
            ('国家/语言/月龄段/购买力/渠道来源/行为特征', '人群画像六维可执行字段', '-', '社群标签与调研'),
            ('复购周期', '按宝宝月龄段折算的预计复购间隔', '天', '附件02月龄段基准'),
            ('合规状态', '自有授权/平台API合规/法务确认中三态', '-', '法务与数据治理台账')],
           [34, 72, 14, 30])
ws = wb.create_sheet('口径说明')
fill_sheet(ws, '人群池口径与跨境合规说明', ['项目', '内容'],
           [('池规模口径', '池规模为去重后可识别人数；候选人群规模为池内细分人群规模，P1池含G1+G5两个细分人群。'),
            ('覆盖率口径', '覆盖率=合规可触达人数/池规模；冻结池覆盖率仅作备查，不进入Q4触达测算。'),
            ('语言口径', '语言字段记录人群母语/主要使用语言，决定触达素材语种（EX-02）：G4繁中为主须繁体中文落地页，G7英文人群本期不制作英文素材。'),
            ('合规口径', 'P5/P9数据来源法务确认中，Q4窗口冻结（SG-09/EX-01）；自有池与平台API合规导入不受影响。'),
            ('币种口径', '全部成本与CAC以USD计；预算$440,000按附件04汇率折算内部核算（1 USD=6.95 CNY）。'),
            ('非新客口径', 'P8自有私域老客池属复购唤醒域，G10不参与拉新评分（SG-08）。')],
           [18, 120])
save(wb, ATT, '附件01_人群池来源与数据字典.xlsx')

# ============ 附件02 候选人群画像与指标 ============
MONTH_AGE = [
    ('孕晚期~3月龄', 1.2, '约25~30天', '30%~45%', 'G1'),
    ('0-6月龄', 1.0, '约30天', '35%~45%', 'G2'),
    ('6-18月龄', 0.8, '约40天', '30%~40%', 'G3'),
    ('0-12月龄', 0.9, '约35天', '28%~38%', 'G4'),
    ('1-3岁', 0.5, '约60天', '25%~38%', 'G5'),
    ('0-24月龄', 0.7, '约45天', '28%~40%', 'G6/G8'),
    ('0-36月龄', 0.6, '约50天', '25%~38%', 'G7/G10'),
    ('泛母婴（非特化）', '不适用', '不适用', '15%~25%', 'G9'),
]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '候选人群画像'
rows = [(g['code'], g['name'], g['pool'], g['country'], g['lang'], g['age_stage'], g['rep_cycle'], g['power'],
         g['channel'], g['behavior'], g['size'], g['cov'], POOL_BY_CODE[g['pool']]['compliance'],
         g['fit'], g['conv'], g['cost'], g['rep'], g['note']) for g in GROUPS]
fill_sheet(ws, f'{BRAND} · {CAMPAIGN}候选人群画像与指标（10人群，基准日{DECISION_DATE}）',
           ['人群编码', '人群名称', '所属池', '国家/区域', '语言', '宝宝月龄段/孕期阶段', '参考复购周期', '购买力',
            '渠道来源', '行为特征', '池规模(人)', '覆盖率%', '数据合规状态', '人群适配度', '首购转化率%',
            '单触达成本USD', '12个月预期复购率%', '备注'],
           rows, [9, 30, 8, 18, 16, 18, 14, 8, 40, 44, 11, 9, 20, 10, 11, 13, 15, 22])
ws = wb.create_sheet('月龄段与复购周期基准')
fill_sheet(ws, '宝宝月龄段→复购周期基准（跨境奶粉品类）',
           ['月龄段/阶段', '参考月均消耗罐数', '参考复购周期', '12个月预期复购率区间', '对应人群'],
           [(a, b, c, d, e) for a, b, c, d, e in MONTH_AGE],
           [20, 18, 16, 20, 14])
ws = wb.create_sheet('画像字段说明')
fill_sheet(ws, '人群画像六维字段说明（可执行字段要求）',
           ['维度', '字段', '取值示例', '用途'],
           [('国家/区域', 'country', '美国/加拿大、澳新、英国、新马、日韩、德法、北美、东南亚、全球', '决定清关时效、季节指数与素材市场'),
            ('语言', 'lang', '简体中文、繁体中文为主、英文、马来语/英文混合', '决定触达素材语种（EX-02）'),
            ('宝宝月龄段/孕期阶段', 'age_stage', '孕晚期~3月龄、0-6月龄、6-18月龄、1-3岁、泛母婴', '决定复购周期与消耗频次'),
            ('购买力', 'power', '高、中高、中、低中', '决定客单价承受力与分层优先级'),
            ('渠道来源', 'channel', '母婴论坛/微信群/华人超市/本地母婴店/FB社群/第三方DMP/私域邮件', '决定触达成本与合规路径'),
            ('行为特征', 'behavior', '跨境搜货/清关时效敏感/直播带货转化高/代购比价/需英文素材', '决定素材卖点与转化假设')],
           [18, 24, 60, 50])
save(wb, ATT, '附件02_候选人群画像与指标.xlsx')

# ============ 附件03 人群评分模型与分层规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '评分模型SG规则'
fill_sheet(ws, '人群评分模型与分层规则（SG-01~10）',
           ['规则编号', '规则内容', '参数/阈值', '适用对象'],
           [('SG-01', '综合得分=0.30×人群适配度+0.20×规模分+0.25×转化分+0.15×成本分+0.10×复购周期分', '五维权重合计1.00', 'G1~G9'),
            ('SG-02', '规模分=MIN(池规模/30000,1)×100', '上限30,000人', 'G1~G9'),
            ('SG-03', '转化分=MIN(首购转化率/4.0%,1)×100', '基准转化率4.0%', 'G1~G9'),
            ('SG-04', '成本分=clip((14-单触达成本)/14,0,1)×100', '基准成本$14/人，下限0', 'G1~G9'),
            ('SG-05', '复购周期分=MIN(12个月预期复购率/40%,1)×100', '基准复购率40%', 'G1~G9'),
            ('SG-06', 'T1主攻=综合得分≥78且首购转化率≥3.5%且单触达成本≤$10.0且池规模≥10,000', '四条件同时满足', 'G1~G9'),
            ('SG-07', 'T2培育=综合得分≥65且池规模≥6,000且不满足T1', '非T1前提', 'G1~G9'),
            ('SG-08', 'T3观察=未满足T1/T2；已购老客复购唤醒、弃购激活等非新客人群不参与评分、不计算得分，单列排除并移交客户生命周期运营域', '排除不评分', 'G1~G10'),
            ('SG-09', '合规冻结=第三方爬虫采集、代购群转售、第三方DMP等来源人群法务确认中，本期Q4不可触达；分层结果保留、执行冻结', '法务确认前不触达', 'G1~G9'),
            ('SG-10', '触达测算：可触达=池规模×覆盖率；预期新客=可触达×首购转化率（四舍五入取整）；触达成本=可触达×单触达成本；CAC=触达成本÷预期新客', '金额单位USD', '纳入计划人群')],
           [10, 92, 26, 12])
ws = wb.create_sheet('分层边界判定')
fill_sheet(ws, '分层边界与判定说明', ['判定项', '规则', '本题实例'],
           [('T1转化门槛', '首购转化率≥3.5%（含等于）', 'G4转化率3.5%恰等于门槛→满足T1条件'),
            ('T1得分门槛', '综合得分≥78', 'G4得分79.2达标；G3得分75.5未达标落T2'),
            ('T2/T3分界', '综合得分65为分界', 'G8得分65.6≥65落T2；G7得分64.6<65落T3，相差1.0分'),
            ('T2规模门槛', '池规模≥6,000', 'G8规模9,800满足；G9规模42,000满足但得分59.4落T3'),
            ('排除规则', '非新客人群不参与评分', 'G10已购老客复购唤醒不计算得分，其9.5%转化/$2.4成本为召回口径'),
            ('合规冻结', '分层保留、执行冻结', 'G6得分69.2为T2但P5数据法务确认中→冻结不纳入；G9本为T3')],
           [16, 56, 88])
ws = wb.create_sheet('归一化计算示例')
ex_rows = []
for g in [GROUP_BY_CODE['G1'], GROUP_BY_CODE['G8'], GROUP_BY_CODE['G4']]:
    s = g['subs']
    ex_rows.append((g['code'], g['name'], g['size'], s['规模分'], g['conv'], s['转化分'], g['cost'],
                    s['成本分'], g['rep'], s['复购周期分'], g['fit'], g['score'], g['tier']))
fill_sheet(ws, '分项分归一化与综合得分计算示例（全量见交付物）',
           ['人群', '名称', '池规模', '规模分', '转化率%', '转化分', '成本$', '成本分', '复购率%', '复购周期分',
            '适配度', '综合得分', '分层'],
           ex_rows, [7, 30, 10, 9, 9, 9, 8, 9, 9, 11, 9, 10, 8])
save(wb, ATT, '附件03_人群评分模型与分层规则.xlsx')

# ============ 附件04 跨境市场基准与季节指数 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '汇率基准'
fill_sheet(ws, '跨境预算汇率基准（2026-11-20）',
           ['币种对', '汇率', '用途'],
           [('USD/CNY', f'1 USD = {CNY_PER_USD} CNY', '预算折算内部核算'),
            ('EUR/USD', '1 EUR = 1.16 USD', '欧洲市场代理返点折算'),
            ('GBP/USD', '1 GBP = 1.27 USD', '英国市场代理返点折算'),
            ('AUD/USD', '1 AUD = 0.66 USD', '澳新市场代理返点折算'),
            ('SGD/USD', '1 SGD = 0.74 USD', '东南亚市场代理返点折算'),
            ('JPY/USD', '1 JPY = 0.0067 USD', '日韩市场代理返点折算'),
            ('NZD/USD', '1 NZD = 0.60 USD', '新西兰市场代理返点折算')],
           [12, 22, 52])
ws = wb.create_sheet('清关时效')
fill_sheet(ws, '分市场清关时效与触达影响',
           ['市场', '清关时效区间', '中位天数', '对触达的影响'],
           [('美国/加拿大', '3~5天', 4, '时效承诺可写4~7天全程'),
            ('澳大利亚/新西兰', '空运2~3天/海运5~7天', 3, '空运保税可承诺快时效，海运须标注'),
            ('英国', '4~6天', 5, '时效承诺5~8天全程'),
            ('新加坡/马来西亚', '2~4天', 3, '东南亚免税渠道时效最优'),
            ('日本/韩国', '3~5天', 4, '日韩清关顺畅，代购渠道竞争激烈'),
            ('德国/法国', '5~8天', 6, '清关中位6天，素材须标注保税仓与时效承诺，不得承诺全程X天到货（EX-03）')],
           [18, 20, 10, 76])
ws = wb.create_sheet('品类基准')
fill_sheet(ws, '跨境奶粉品类基准（内部历史数据）',
           ['指标', '基准值/区间', '口径说明'],
           [('跨境奶粉客单价', '$120~$180（基准$150）', '单罐800g规格混合客单'),
            ('月均消耗频次', '0-6月龄1.0罐/月；6-18月龄0.8罐/月；1-3岁0.5罐/月', '按宝宝月龄段折算'),
            ('12个月预期复购率区间', '25%~45%', '首购后12个月内再次购买'),
            ('CAC回收期参考', '按客单$150×复购率30%≈首年$45~60毛利回收', '毛利口径，不含退货'),
            ('LTV参考', '高复购月龄段（0-6月龄）12个月LTV约为泛母婴人群2~3倍', '复购周期分权重依据'),
            ('复购周期分母', '12个月预期复购率基准40%', 'SG-05归一化上限')],
           [24, 60, 60])
ws = wb.create_sheet('Q4季节指数')
season = [
    ('美国/加拿大', 1.15, '感恩节后~圣诞', 'G1/G5/G7'),
    ('澳大利亚/新西兰', 1.20, '圣诞~新年', 'G2'),
    ('英国', 1.10, '圣诞档', 'G3'),
    ('新加坡/马来西亚', 0.95, '年末促销淡季', 'G4'),
    ('日本/韩国', 1.05, '年末年货档', 'G6'),
    ('德国/法国', 1.10, '圣诞档', 'G8'),
]
fill_sheet(ws, 'Q4跨境奶粉市场季节指数（2026 Q4）',
           ['市场', '季节指数', '峰值窗口', '对应候选人群'],
           [(a, b, c, d) for a, b, c, d in season],
           [20, 10, 22, 16])
ws = wb.create_sheet('市场与人群对应')
fill_sheet(ws, '市场-人群-池对应关系',
           ['市场', '人群池', '候选人群', 'Q4可用性', '排程建议'],
           [('美加', 'P1', 'G1/G5', '可用', '12月上旬启动（指数1.15）'),
            ('澳新', 'P2', 'G2', '可用', '12月上旬优先启动（指数1.20全场最高）'),
            ('英国', 'P3', 'G3', '可用', '12月中旬启动（指数1.10）'),
            ('新马', 'P4', 'G4', '可用', '可后置至1月年货档（指数0.95淡季）'),
            ('日韩', 'P5', 'G6', '冻结', '法务确认后复评（指数1.05）'),
            ('北美英文界面', 'P6', 'G7', '可用（T3不触达）', '培育观察'),
            ('德法', 'P7', 'G8', '可用', '12月中旬启动但清关6天须标注时效（指数1.10）'),
            ('全球私域', 'P8', 'G10', '排除（非新客）', '移交复购唤醒序列'),
            ('东南亚DMP', 'P9', 'G9', '冻结', '法务确认后复评')],
           [14, 8, 12, 18, 56])
save(wb, ATT, '附件04_跨境市场基准与季节指数.xlsx')

# ============ 附件05 Q4目标与合规约束 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '目标TG-01~04'
fill_sheet(ws, 'Q4跨境拉新目标（TG-01~04）',
           ['目标编号', '目标内容', '阈值/口径', '判定方式'],
           [('TG-01', 'Q4跨境拉新触达预算上限', f'≤ ${BUDGET_USD:,}（USD）', '纳入计划人群触达成本合计≤预算'),
            ('TG-02', 'Q4预期新客数下限', f'≥ {TARGET_NEW:,}人', '纳入计划人群预期新客合计≥目标'),
            ('TG-03', 'T1主攻人群全量触达', 'T1全部4人群在覆盖率内全量触达', 'T1人群均纳入计划且未缩量'),
            ('TG-04', 'T2培育人群触达顺序', '按综合得分降序纳入；单个人群触达成本超出剩余预算时延后至Q4中期追加评估，不拆分人群部分触达', 'T2顺序=得分降序；延后人群须给出预算缺口')],
           [10, 52, 62, 52])
ws = wb.create_sheet('合规约束EX-01~04')
fill_sheet(ws, '跨境合规与执行约束（EX-01~04）',
           ['约束编号', '约束内容', '影响人群', '执行要求'],
           [('EX-01', '第三方爬虫采集、代购群转售、第三方DMP等来源数据法务确认中，Q4窗口不可触达', 'G6/G9', '分层保留、执行冻结；法务确认后方可复评'),
            ('EX-02', '触达素材须使用人群母语：G4繁中为主须繁体中文落地页；G7英文人群本期不制作英文素材', 'G4/G7', '素材语种与人群语言字段一一对应'),
            ('EX-03', '清关中位≥5天市场（德法6天）的素材须标注保税仓与时效承诺，不得承诺全程X天到货', 'G8', '落地页含时效说明与保税仓标识'),
            ('EX-04', 'Q4预算以USD计${:,}；当地代理返点按附件04汇率折算；不得超预算'.format(BUDGET_USD), '全部', '成本台账统一USD口径，返点折算留痕')],
           [10, 76, 14, 60])
ws = wb.create_sheet('预算与币种口径')
fill_sheet(ws, '预算与币种口径说明', ['项目', '内容'],
           [('预算币种', 'USD；Q4拉新触达预算上限$440,000'),
            ('折算汇率', '1 USD=6.95 CNY（附件04，2026-11-20基准）'),
            ('成本口径', '单触达成本=素材/投放/渠道费合计/触达人数；CAC=触达成本÷预期新客'),
            ('返点口径', '当地代理返点按市场货币折算USD后冲减触达成本，折算留痕'),
            ('冻结处理', '冻结人群不产生成本；延后人群成本不计入本期预算')],
           [18, 110])
ws = wb.create_sheet('KPI核对口径')
fill_sheet(ws, 'KPI核对计算口径', ['KPI', '公式', '本题复算入口'],
           [('计划触达成本', 'Σ(纳入人群 可触达×单触达成本)', '交付物触达测算表合计行'),
            ('计划预期新客', 'Σ(可触达×首购转化率)四舍五入取整', '交付物触达测算表合计行'),
            ('计划CAC', '计划触达成本÷计划预期新客', '交付物触达测算表合计行'),
            ('预算结余', '预算-计划触达成本', 'TG-01判定'),
            ('延后缺口', '延后人群触达成本-预算结余', 'TG-04判定；G8缺口=$44,688-$31,795=$12,893')],
           [18, 56, 60])
save(wb, ATT, '附件05_Q4目标与合规约束.xlsx')

# ============ 交付物 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '人群评分与分层'
rows = []
for g in GROUPS:
    if g['score'] is None:
        rows.append((g['code'], g['name'], g['country'], g['lang'], g['size'], '—', '—', '—', '—', '—', '—', '排除',
                     '已购老客复购唤醒，属生命周期域非新客，不参与评分（SG-08）'))
    else:
        s = g['subs']
        rows.append((g['code'], g['name'], g['country'], g['lang'], g['size'], g['fit'], s['规模分'], s['转化分'],
                     s['成本分'], s['复购周期分'], g['score'], g['tier'],
                     ('合规冻结：' + POOL_BY_CODE[g['pool']]['compliance'] + '；执行冻结不纳入计划' if g['frozen']
                      else '纳入计划' if g in PLAN else '延后Q4中期追加')))
fill_sheet(ws, f'{BRAND} · {CAMPAIGN}人群评分与分层表（基准日{DECISION_DATE}）',
           ['人群', '名称', '国家/区域', '语言', '池规模', '适配度', '规模分', '转化分', '成本分', '复购周期分',
            '综合得分', '分层', '判定备注'],
           rows, [7, 32, 16, 16, 10, 8, 8, 8, 8, 10, 9, 8, 52])
ws = wb.create_sheet('触达测算与执行计划')
rows = [(g['code'], g['name'], g['reach'], g['new'], g['cost_total'], g['cac'], '纳入') for g in PLAN]
rows.append(('合计', f'纳入{len(PLAN)}人群', PLAN_REACH, PLAN_NEW, PLAN_COST, PLAN_CAC, '—'))
for g in DEFERRED:
    rows.append((g['code'], g['name'] + '（延后）', g['reach'], g['new'], g['cost_total'], g['cac'], '延后Q4中期追加'))
for g in FROZEN_GROUPS:
    if g not in DEFERRED:
        rows.append((g['code'], g['name'] + '（冻结备查）', g['reach'], g['new'], g['cost_total'], g['cac'], '合规冻结不纳入'))
fill_sheet(ws, 'Q4触达测算与执行计划（SG-10；金额USD）',
           ['人群', '名称', '可触达', '预期新客', '触达成本', 'CAC', '纳入状态'],
           rows, [7, 40, 10, 10, 12, 10, 18])
ws = wb.create_sheet('合规冻结与排除')
fill_sheet(ws, '合规冻结与非新客排除说明', ['人群', '类型', '原因', '处置'],
           [('G6 日韩华人留学生家庭', '合规冻结', 'P5数据来自第三方爬虫采集+代购群转售，法务确认中Q4不可触达（SG-09/EX-01）',
             '分层保留T2，执行冻结不纳入计划；法务确认后Q4中期复评'),
            ('G9 第三方DMP东南亚泛母婴人群', '合规冻结+T3', 'P9第三方DMP数据法务确认中，且非华人特化适配仅55分（SG-09/EX-01）',
             '分层T3，执行冻结；法务确认后仍须重评适配度'),
            ('G10 自有私域跨境老客复购唤醒', '非新客排除', '已购老客属客户生命周期/复购运营域，非拉新新客（SG-08）',
             '不参与评分不计算得分；移交复购唤醒序列管理，不占拉新预算'),
            ('G7 英文界面华裔二代妈妈', 'T3观察', '得分64.6<65压线落T3；英文素材本期不制作（EX-02）',
             '培育观察，待素材与转化数据积累后复评')],
           [30, 14, 76, 66])
ws = wb.create_sheet('Q4执行计划与KPI核对')
fill_sheet(ws, 'Q4执行计划与KPI核对（TG-01~04）',
           ['核对项', '计算/口径', '结果', '判定'],
           [('纳入人群', 'T1全量4个+T2合规可用按得分降序（G3 75.5→G8 65.6）',
             'G1/G5/G2/G4+G3共5人群', '满足TG-03/TG-04'),
            ('计划触达成本', 'Σ(可触达×单触达成本)', f'${PLAN_COST:,}', f'≤${BUDGET_USD:,}（TG-01）'),
            ('计划预期新客', 'Σ(可触达×转化率)取整', f'{PLAN_NEW:,}人', f'≥{TARGET_NEW:,}人（TG-02）'),
            ('计划CAC', '触达成本÷预期新客', f'${PLAN_CAC}', '参考值'),
            ('预算结余', f'${BUDGET_USD:,}-${PLAN_COST:,}', f'${BUDGET_LEFT:,}', '留作Q4中期追加'),
            ('G8延后判定', f'G8触达成本${DEFERRED_COST_NEED:,} vs 剩余${BUDGET_LEFT:,}',
             f'缺口${DEFERRED_EXTRA:,}，延后Q4中期追加评估', '满足TG-04'),
            ('币种折算', f'${PLAN_COST:,}×{CNY_PER_USD}', f'≈¥{PLAN_CNY:,}', '内部核算口径')],
           [18, 52, 40, 44])
ws = wb.create_sheet('口径与季节指数建议')
fill_sheet(ws, '口径说明与分市场排程建议', ['项目', '内容'],
           [('评分口径', '综合得分=0.30适配+0.20规模+0.25转化+0.15成本+0.10复购周期；G10不参与评分'),
            ('复购周期分价值', '0-6月龄高复购人群（G2复购率42%封顶100分）获得加权，是本模型区别于国内四维定义的跨境口径核心'),
            ('分市场排程', '澳新指数1.20/北美1.15圣诞档12月上旬优先启动G2/G1/G5；英欧1.10随后；东南亚0.95淡季G4可后置至1月年货档；日韩待G6合规确认'),
            ('清关约束', '德法清关中位6天（EX-03），G8素材须标注保税仓与时效承诺；延后处理与时效风险一致'),
            ('素材语种', 'EX-02：G4须繁体中文落地页；G7英文人群本期不制作英文素材'),
            ('预算口径', 'USD计价$440,000；结余$31,795留作中期追加；G8全量需追加$44,688（缺口$12,893）')],
           [18, 120])
save(wb, DEL, '跨境奶粉Q4目标新客人群定义与优先级表.xlsx')

# ============ stats.json ============
pool_stats = OrderedDict()
for p in POOLS:
    pool_stats[p['code']] = OrderedDict([
        ('name', p['name']), ('countries', p['countries']), ('size', p['size']),
        ('compliance', p['compliance']), ('covers', p['covers']),
        ('covered_group_size', sum(GROUP_BY_CODE[c]['size'] for c in p['covers'])),
    ])

group_stats = OrderedDict()
for g in GROUPS:
    group_stats[g['code']] = OrderedDict([
        ('name', g['name']), ('pool', g['pool']), ('country', g['country']), ('lang', g['lang']),
        ('age_stage', g['age_stage']), ('power', g['power']), ('size', g['size']),
        ('coverage_pct', g['cov']), ('fit', g['fit']), ('conv_pct', g['conv']),
        ('cost_usd', g['cost']), ('repurchase12m_pct', g['rep']),
        ('subscores', None if g['subs'] is None else dict(g['subs'])),
        ('score', g['score']), ('tier', g['tier']), ('frozen', g['frozen']),
        ('reach', g['reach']), ('new_customers', g['new']),
        ('cost_total_usd', g['cost_total']), ('cac_usd', g['cac']),
    ])

stats = OrderedDict([
    ('brand', BRAND), ('campaign', CAMPAIGN), ('decision_date', DECISION_DATE), ('launch_date', LAUNCH_DATE),
    ('budget_usd', BUDGET_USD), ('target_new_customers', TARGET_NEW), ('fx_cny_per_usd', CNY_PER_USD),
    ('pools', OrderedDict([('total_size', POOL_TOTAL), ('by_pool', pool_stats)])),
    ('scoring', OrderedDict([
        ('formula', '0.30×适配度+0.20×规模分+0.25×转化分+0.15×成本分+0.10×复购周期分'),
        ('scale_cap', 30000), ('conv_benchmark_pct', 4.0), ('cost_benchmark_usd', 14.0),
        ('repurchase_benchmark_pct', 40.0),
        ('t1_rule', '得分≥78且转化≥3.5%且成本≤$10且规模≥10,000'),
        ('t2_rule', '得分≥65且规模≥6,000且非T1'),
        ('by_group', group_stats),
    ])),
    ('tiers', OrderedDict([
        ('T1', [g['code'] for g in sorted(T1, key=lambda x: -x['score'])]),
        ('T2', [g['code'] for g in sorted(T2, key=lambda x: -x['score'])]),
        ('T3', [g['code'] for g in sorted(T3, key=lambda x: -x['score'])]),
        ('excluded', [g['code'] for g in EXCLUDED]),
        ('counts', dict(TIER_COUNT)),
        ('frozen', [g['code'] for g in FROZEN_GROUPS]),
    ])),
    ('plan', OrderedDict([
        ('included', [g['code'] for g in PLAN]),
        ('deferred', [{'code': g['code'], 'cost_usd': g['cost_total'], 'need_extra_usd': DEFERRED_EXTRA} for g in DEFERRED]),
        ('reach_total', PLAN_REACH), ('new_customers_total', PLAN_NEW),
        ('cost_total_usd', PLAN_COST), ('cac_usd', PLAN_CAC),
        ('budget_left_usd', BUDGET_LEFT), ('budget_left_cny', round(BUDGET_LEFT * CNY_PER_USD)),
        ('plan_cost_cny', PLAN_CNY),
    ])),
    ('season_index', OrderedDict((m, idx) for m, idx, _, _ in season)),
    ('identity', '10=9评分+1排除(G10); 分层4+3+2+1=10; T1={G1,G2,G4,G5} T2={G3,G6,G8} T3={G7,G9}; '
                 '得分G1=87.2/G5=80.8/G2=80.7/G4=79.2/G3=75.5/G6=69.2/G8=65.6/G7=64.6/G9=59.4; '
                 '计划5人群=G1+G5+G2+G4+G3; 59596=14300+10500+11100+14880+8816; 2502=601+525+511+521+344; '
                 '408205=97240+84000+83250+71424+72291; 163.15=408205/2502; 31795=440000-408205; '
                 '452893=408205+44688>440000故G8延后; 缺口12893=44688-31795; 池合计207500=47000+18500+15200+24000+12800+31000+9800+7200+42000'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done;', stats['identity'][:120])
