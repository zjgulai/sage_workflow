#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037467601342244 制定转化实验假设（P1 meta_hit=true）
# 场景：棉朵BloomBaby Shopify US 结算页运费模板简化；多候选版本 ICE 比选后择一验证。
# 本脚本重算全部关键数字：基线完成率/放弃率、ICE、效应量、样本量、多版本分流惩罚。

import json
import math
import os
import sys
from datetime import date, timedelta
from statistics import NormalDist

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

TID = '7709037467601342244'
BASE_DATE = '2025-11-01'
DATA_START = date(2025, 10, 4)
DATA_END = date(2025, 10, 31)
TEST_START = date(2025, 12, 8)
TEST_END = date(2025, 12, 14)
ALPHA = 0.05
POWER = 0.80
MDE_REL_ABANDON = 0.04
SELECTED_ID = 'SV-02'

# 28 天周度基线：结算页运费模块曝光会话 → 同会话支付成功。
WEEKLY = [
    ('W1', date(2025, 10, 4), date(2025, 10, 10), 16600, 7650),
    ('W2', date(2025, 10, 11), date(2025, 10, 17), 16900, 7730),
    ('W3', date(2025, 10, 18), date(2025, 10, 24), 16700, 7590),
    ('W4', date(2025, 10, 25), date(2025, 10, 31), 16600, 7624),
]
EXPO_W = [102, 98, 100, 101, 99, 104, 96]
PAY_W = [99, 101, 100, 98, 102, 100, 100]

#  cohort/设备/渠道分层；人数必须勾稽到总盘。
COHORTS = [
    ('运费正价·距免邮≥$10', 31150, 11920, '购物车金额低于$39；标准运费$6.90'),
    ('运费正价·距免邮<$10', 12730, 5540, '接近$49免邮门槛；仍有运费曝光'),
    ('已满足免邮', 22920, 13134, '购物车金额≥$49；运费为$0'),
]
DEVICES = [
    ('移动端', 43420, 18970), ('桌面端', 20040, 9980), ('平板', 3340, 1644),
]
CHANNELS = [
    ('Direct', 18704, 9250), ('Organic Search', 14696, 6880),
    ('Paid Search', 13360, 6300), ('Paid Social', 12024, 4980),
    ('Email/CRM', 8016, 3184),
]

# 候选版本。effect_mid 为全量运费模块曝光会话中的预期相对放弃率下降中值。
CANDIDATES = [
    dict(id='SV-01', name='满免门槛差额动态提示', reach_n=43880,
         variable='仅把运费模块首行替换为“再买$X即可免邮”动态差额提示',
         hypothesis='若结算页运费模块前置动态满免差额提示，则用户理解门槛并可就地决策，结算放弃率下降。',
         low=3.8, mid=5.3, high=6.4, confidence=3, cost=8,
         evidence='E-01/E-03/E-04', risk='可能诱发返回购物车；须监控AOV与回退率'),
    dict(id='SV-02', name='运费明细默认折叠', reach_n=43880,
         variable='仅把运费构成明细默认折叠为一行总运费，保留“查看明细”展开入口',
         hypothesis='若结算页将运费明细默认折叠为一行总运费，则费用认知负荷与惊吓感下降，结算放弃率下降。',
         low=3.1, mid=4.3, high=5.5, confidence=4, cost=5,
         evidence='E-03/E-04/E-06', risk='用户仍须能展开明细；不得隐藏费用'),
    dict(id='SV-03', name='预估运费前置', reach_n=66800,
         variable='仅在地址填写完成前按IP/默认邮编展示预估运费，地址确认后替换为精确运费',
         hypothesis='若预估运费在地址完成前展示，则费用不确定性更早消除，结算放弃率下降。',
         low=2.5, mid=3.8, high=5.0, confidence=3, cost=11,
         evidence='E-02/E-06', risk='预估与精确运费差异须≤$0.50'),
    dict(id='SV-04', name='配送方式默认推荐卡', reach_n=48370,
         variable='仅把多个配送方式合并为一张默认推荐卡，其他选项收起',
         hypothesis='若配送方式默认推荐卡减少并列选择，则选择摩擦下降，结算放弃率下降。',
         low=1.9, mid=3.0, high=4.4, confidence=2, cost=9,
         evidence='E-03/E-06', risk='不得默认升级更贵配送方式'),
    dict(id='SV-05', name='移动端运费摘要吸底', reach_n=43420,
         variable='仅在移动端底部固定一行运费+订单合计摘要',
         hypothesis='若移动端持续可见运费摘要，则价格透明度提高，结算放弃率下降。',
         low=1.2, mid=2.2, high=3.3, confidence=2, cost=6,
         evidence='E-05/E-03', risk='遮挡支付按钮时立即回滚'),
]

BOUNDARY = [
    ('BX-01', '门槛提示+明细折叠+结算页首屏视觉重构捆绑上线', '驳回：违反HY-01单变量；必须拆成独立假设'),
    ('BX-02', '把免邮门槛从$49降至$39', '驳回：改变真实价格/补贴，不是运费展示模板变量'),
    ('BX-03', '仅调整配送方式排序，预期放弃率下降1.6%', '不予立项：低于MDE 4.0%，现有流量下不值得验证'),
    ('BX-04', '黑五窗口2025-11-28~12-02或与支付按钮实验重叠启动', '延期：违反HY-08日历互斥；须改用干净窗口'),
]

RULES = [
    ('HY-01', '单变量边界', '一次实验只允许一个运费展示模板变量；不得同时改价格、门槛、视觉品牌或支付元素。'),
    ('HY-02', '主指标口径', '主指标=运费模块曝光会话→同会话支付成功完成率；放弃率=1-完成率。'),
    ('HY-03', '基线窗口', '基线使用2025-10-04~2025-10-31共28天；剔除员工/QA/机器人会话。'),
    ('HY-04', '效应量口径', 'MDE定义为结算放弃率的相对下降4.0%，不是完成率的相对提升4.0%。'),
    ('HY-05', 'ICE评分', 'Impact按全量预期相对放弃率下降中值分档：≥5%=5，≥4%=4，≥3%=3，≥2%=2，否则1；Ease按成本≤5/≤8/≤12/≤16/>16人天映射5/4/3/2/1；ICE=Impact×Confidence×Ease。平分先比Impact再比成本。'),
    ('HY-06', '样本量公式', '双侧α=0.05、power=80%；n/臂=(z0.975+z0.80)^2×[p0(1-p0)+p1(1-p1)]/(p1-p0)^2；p1=1-(1-p0)×(1-MDE)。'),
    ('HY-07', '多版本分流惩罚', 'K个测试版本+1个对照等比例分流；单臂日流量=T/(K+1)；原始天数=(K+1)n/T；相对两臂实验的流量惩罚=(K+1)/2。'),
    ('HY-08', '周期与日历', '实验时长=ceil(原始天数)，下限7天；避开双11、黑五、圣诞峰值，且不得与结算链路其他实验重叠。'),
    ('HY-09', '护栏指标', 'AOV下降>1.0%、运费客服咨询率上升>10%、结算错误率上升>0.2pp、p75运费模块渲染耗时上升>150ms，任一触发即暂停复核。'),
    ('HY-10', '输出要求', '交付候选假设比选、效应量估计、样本量与分流惩罚、选定版本假设书、边界判例、排期护栏与口径说明。'),
]

EVIDENCE = [
    ('E-01', 'EXP-2025-06-02 购物车页满免进度条实验', '目标 cohort 放弃率相对下降6.4%，显著；但发生在购物车页，迁移到结算页需降置信', 'SV-01'),
    ('E-02', 'EXP-2025-04-11 结算预估运费预填实验', '全量放弃率相对下降2.9%，显著；变量是预填逻辑而非展示模板', 'SV-03'),
    ('E-03', '2025-10会话回放n=180（运费正价放弃会话）', '31.1%反复展开运费明细；24.4%点击运费政策；18.9%看费后返回购物车', 'SV-01/SV-02/SV-04/SV-05'),
    ('E-04', '2025-10可用性访谈n=12', '7/12无法解释$6.90+$2.20附加费构成；5/12误读$49免邮门槛', 'SV-01/SV-02'),
    ('E-05', 'EXP-2024-12移动端吸底价格摘要实验', '全量放弃率相对下降1.1%，不显著；且存在遮挡支付按钮投诉', 'SV-05'),
    ('E-06', '2025-10客服工单n=486（运费相关）', '费用构成疑问42%、免邮门槛疑问31%、配送时效疑问18%', 'SV-02/SV-03/SV-04'),
]

BASE_GUARDS = [
    ('AOV', '$67.80', '相对对照下降>1.0%'),
    ('结算错误率', '1.8%', '上升>0.2pp'),
    ('运费客服咨询率', '3.2次/千会话', '上升>10%'),
    ('p75运费模块渲染耗时', '820ms', '上升>150ms'),
]

BLACKOUTS = [
    ('双11', '2025-11-08~2025-11-21'), ('黑五', '2025-11-28~2025-12-02'),
    ('圣诞峰值', '2025-12-15~2025-12-25'),
]


def spread(total, weights):
    vals, acc, done = [], 0, 0
    for i, w in enumerate(weights):
        if i == len(weights) - 1:
            vals.append(total - done)
        else:
            acc += w
            v = round(total * acc / sum(weights)) - done
            vals.append(v)
            done += v
    assert sum(vals) == total and min(vals) > 0
    return vals


def table(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)


def save(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def pct(x, nd=2):
    return f'{x*100:.{nd}f}%'


def money(x):
    return f'${x:,.2f}'


def daily_rows():
    rows = []
    for wk, st, en, expo, pay in WEEKLY:
        exps, pays = spread(expo, EXPO_W), spread(pay, PAY_W)
        for i in range(7):
            d = st + timedelta(days=i)
            rows.append((wk, d.isoformat(), exps[i], pays[i], exps[i] - pays[i], round(pays[i] / exps[i], 6)))
    assert len(rows) == 28 and rows[0][1] == DATA_START.isoformat() and rows[-1][1] == DATA_END.isoformat()
    return rows


def impact_score(mid):
    for lo, score in [(5, 5), (4, 4), (3, 3), (2, 2)]:
        if mid >= lo:
            return score
    return 1


def ease_score(cost):
    if cost <= 5:
        return 5
    if cost <= 8:
        return 4
    if cost <= 12:
        return 3
    if cost <= 16:
        return 2
    return 1


def compute():
    expo = sum(x[3] for x in WEEKLY)
    pay = sum(x[4] for x in WEEKLY)
    aband = expo - pay
    assert expo == 66800 and pay == 30594
    assert sum(x[1] for x in COHORTS) == expo and sum(x[2] for x in COHORTS) == pay
    assert sum(x[1] for x in DEVICES) == expo and sum(x[2] for x in DEVICES) == pay
    assert sum(x[1] for x in CHANNELS) == expo and sum(x[2] for x in CHANNELS) == pay

    p0 = pay / expo
    q0 = 1 - p0
    p1 = 1 - q0 * (1 - MDE_REL_ABANDON)
    delta = p1 - p0
    za = NormalDist().inv_cdf(1 - ALPHA / 2)
    zp = NormalDist().inv_cdf(POWER)
    n_float = (za + zp) ** 2 * (p0 * (1 - p0) + p1 * (1 - p1)) / delta ** 2
    n = math.ceil(n_float)
    total2 = 2 * n
    daily_t = expo / 28
    scenarios = []
    for k in range(1, 6):
        raw = (k + 1) * n / daily_t
        scenarios.append(dict(k=k, arms=k + 1, share=1 / (k + 1), arm_daily=daily_t / (k + 1),
                              raw=raw, days=max(7, math.ceil(raw)), penalty=(k + 1) / 2,
                              per_arm_loss=1 - 2 / (k + 1)))
    mult = []
    for k in range(1, 6):
        a2 = ALPHA / k
        zaa = NormalDist().inv_cdf(1 - a2 / 2)
        nf = (zaa + zp) ** 2 * (p0 * (1 - p0) + p1 * (1 - p1)) / delta ** 2
        nk = math.ceil(nf)
        raw = (k + 1) * nk / daily_t
        mult.append(dict(k=k, alpha=a2, z=zaa, n=nk, raw=raw, days=max(7, math.ceil(raw))))

    for c in CANDIDATES:
        c['reach'] = c['reach_n'] / expo
        c['impact'] = impact_score(c['mid'])
        c['ease'] = ease_score(c['cost'])
        c['ice'] = c['impact'] * c['confidence'] * c['ease']
    ranking = sorted(CANDIDATES, key=lambda x: (-x['ice'], -x['impact'], x['cost'], x['id']))
    assert ranking[0]['id'] == SELECTED_ID
    sel = ranking[0]

    pos_expo = sum(x[1] for x in COHORTS if x[0].startswith('运费正价'))
    pos_pay = sum(x[2] for x in COHORTS if x[0].startswith('运费正价'))
    pos_aband = pos_expo - pos_pay
    free = [x for x in COHORTS if x[0] == '已满足免邮'][0]
    free_aband_rate = 1 - free[2] / free[1]
    pos_aband_rate = 1 - pos_pay / pos_expo
    pos_share_aband = pos_aband / aband
    within_effect = 0.06
    expected_rel = pos_share_aband * within_effect
    expected_abs = q0 * expected_rel
    expected_p1 = p0 + expected_abs

    st = dict(expo=expo, pay=pay, aband=aband, p0=p0, q0=q0, p1=p1, delta=delta,
              za=za, zp=zp, n_float=n_float, n_per_arm=n, total_two_arm=total2,
              daily_t=daily_t, scenarios=scenarios, multiplicity=mult,
              pos_expo=pos_expo, pos_pay=pos_pay, pos_aband=pos_aband,
              pos_aband_rate=pos_aband_rate, free_aband_rate=free_aband_rate,
              cohort_gap=pos_aband_rate - free_aband_rate, pos_share_aband=pos_share_aband,
              within_effect=within_effect, expected_rel=expected_rel,
              expected_abs=expected_abs, expected_p1=expected_p1,
              ice={c['id']: dict(impact=c['impact'], confidence=c['confidence'], ease=c['ease'], ice=c['ice'],
                                 rank=[x['id'] for x in ranking].index(c['id']) + 1, reach=c['reach'])
                   for c in CANDIDATES}, selected=sel['id'])
    assert st['n_per_arm'] == 8313 and st['total_two_arm'] == 16626
    assert scenarios[0]['days'] == 7 and scenarios[4]['days'] == 21
    assert round(pos_share_aband * 100, 2) == 72.97
    assert round(expected_rel * 100, 2) == 4.38
    return st


def build_att1():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '实验假设规则'
    table(ws, '棉朵BloomBaby · 附件01 实验假设规则与ICE评分口径（HY-01~10，唯一判定依据）',
          ['规则编号', '规则名称', '判定口径'], RULES, [10, 18, 110])
    ws = wb.create_sheet('评分映射')
    rows = [
        ('Impact', '预期相对放弃率下降中值≥5%', 5), ('Impact', '≥4%且<5%', 4),
        ('Impact', '≥3%且<4%', 3), ('Impact', '≥2%且<3%', 2), ('Impact', '<2%', 1),
        ('Ease', '研发成本≤5人天', 5), ('Ease', '6~8人天', 4), ('Ease', '9~12人天', 3),
        ('Ease', '13~16人天', 2), ('Ease', '>16人天', 1),
    ]
    table(ws, 'ICE评分映射（Impact与Ease；Confidence由证据强度按1~5输入）', ['维度', '输入区间', '分值'], rows, [14, 55, 10])
    save(wb, os.path.join(ATT, '附件01_实验假设规则与ICE评分口径.xlsx'))


def build_att2(st):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '日度基线'
    rows = daily_rows()
    table(ws, '棉朵BloomBaby Shopify US · 附件02 结算页运费模块日度基线（2025-10-04~10-31）',
          ['周', '日期', '运费模块曝光会话', '同会话支付成功', '放弃会话', '完成率'], rows, [8, 13, 16, 16, 12, 11])
    ws = wb.create_sheet('周度汇总')
    rows = [(w, s.isoformat(), e.isoformat(), ex, pay, ex - pay, pct(pay / ex)) for w, s, e, ex, pay in WEEKLY]
    rows.append(('合计', DATA_START.isoformat(), DATA_END.isoformat(), st['expo'], st['pay'], st['aband'], pct(st['p0'])))
    table(ws, '周度汇总与总基线', ['周', '开始', '结束', '曝光会话', '支付成功', '放弃会话', '完成率'], rows,
          [8, 13, 13, 13, 12, 12, 11])
    ws = wb.create_sheet('运费cohort')
    rows = [(n, e, p, e - p, pct(p / e), pct(1 - p / e), note) for n, e, p, note in COHORTS]
    table(ws, '免邮门槛cohort分层（互斥且完备）', ['cohort', '曝光会话', '支付成功', '放弃会话', '完成率', '放弃率', '定义'],
          rows, [24, 12, 12, 12, 11, 11, 48])
    ws = wb.create_sheet('设备渠道分层')
    rows = [('设备', n, e, p, pct(p / e)) for n, e, p in DEVICES] + [('渠道', n, e, p, pct(p / e)) for n, e, p in CHANNELS]
    table(ws, '设备与渠道分层（两层各自完备）', ['分层类型', '分层', '曝光会话', '支付成功', '完成率'], rows, [11, 18, 13, 13, 11])
    ws = wb.create_sheet('护栏基线')
    table(ws, '护栏指标基线（2025-10-04~10-31）', ['指标', '基线', '暂停复核阈值'], BASE_GUARDS, [24, 18, 28])
    save(wb, os.path.join(ATT, '附件02_结算页运费模块基线数据.xlsx'))


def build_att3():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '候选版本'
    rows = []
    for c in CANDIDATES:
        rows.append((c['id'], c['name'], c['variable'], c['hypothesis'], c['reach_n'], pct(c['reach_n'] / 66800),
                     c['low'], c['mid'], c['high'], c['confidence'], c['cost'], c['evidence'], c['risk']))
    table(ws, '棉朵BloomBaby · 附件03 候选运费模板版本（5个有效候选；effect为全量相对放弃率下降%）',
          ['版本ID', '版本名称', '自变量（唯一变更）', '独立假设陈述', '影响会话数', '影响覆盖率',
           '效应下限%', '效应中值%', '效应上限%', 'Confidence(1-5)', '成本(人天)', '证据引用', '主要风险'],
          rows, [9, 22, 52, 60, 12, 12, 10, 10, 10, 14, 10, 16, 46])
    ws = wb.create_sheet('边界案例')
    table(ws, '边界判例输入（不是有效候选，须逐条判定）', ['案例ID', '提议内容', '应判定'], BOUNDARY, [9, 66, 76])
    save(wb, os.path.join(ATT, '附件03_候选版本与边界案例.xlsx'))


def build_att4():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '历史证据'
    table(ws, '棉朵BloomBaby · 附件04 历史证据与效应量依据（证据强度供Confidence评分）',
          ['证据ID', '证据来源', '关键发现', '支持版本'], EVIDENCE, [9, 42, 82, 25])
    ws = wb.create_sheet('效应量推导输入')
    rows = [
        ('正价运费cohort', '曝光43,880、支付17,460、放弃26,420；放弃率60.21%'),
        ('免邮cohort', '曝光22,920、支付13,134、放弃9,786；放弃率42.70%'),
        ('观察性差距', '正价运费cohort放弃率比免邮cohort高17.51pp；仅作上限，不作因果'),
        ('放弃事件占比', '正价运费cohort贡献26,420/36,206=72.97%的放弃事件'),
        ('三角证据', 'E-01/E-03/E-04/E-06支持运费认知摩擦；SV-02采用正价cohort内6.0%相对放弃下降作为保守中值'),
        ('换算公式', '全量相对放弃率下降=正价cohort放弃事件占比×cohort内相对下降'),
    ]
    table(ws, 'SV-02效应量推导输入（计算在交付物完成）', ['项目', '输入/说明'], rows, [22, 110])
    save(wb, os.path.join(ATT, '附件04_历史证据与效应量依据.xlsx'))


def build_att5():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '分流约束'
    rows = [
        ('基线日均合格流量T', '66,800÷28=2,385.714会话/日'),
        ('随机化单位', 'user-level随机；同一用户实验期内粘性分配到同一版本'),
        ('分流约束', 'K个测试版本+1个对照等比例分流；不得中途改比例；员工/QA/机器人剔除'),
        ('周期约束', 'ceil(原始天数)，下限7天；超过21天视为当前流量下不可行'),
        ('多重性敏感性', '若同时检验K个版本，Bonferroni α=0.05/K仅作敏感性分析；正式方案是比选后单版本验证'),
        ('日历约束', '避开双11/黑五/圣诞峰值；结算链路同一窗口只允许一个实验'),
    ]
    table(ws, '棉朵BloomBaby · 附件05 分流约束与实验日历', ['项目', '约束'], rows, [24, 110])
    ws = wb.create_sheet('实验日历')
    rows = [(n, w, '禁入') for n, w in BLACKOUTS] + [
        ('支付按钮实验收尾', '2025-12-01~2025-12-05', '不得重叠'),
        ('拟定验证窗口', '2025-12-08~2025-12-14', '干净窗口，7天'),
        ('圣诞前决策截止', '2025-12-16', '若护栏失败则不放量'),
    ]
    table(ws, '实验日历与互斥窗口', ['事项', '日期窗口', '约束'], rows, [22, 28, 48])
    save(wb, os.path.join(ATT, '附件05_分流约束与实验日历.xlsx'))


def build_deliverable(st):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '候选版本比选'
    ranking = sorted(CANDIDATES, key=lambda x: (-x['ice'], -x['impact'], x['cost'], x['id']))
    rows = []
    for i, c in enumerate(ranking, 1):
        decision = '选定验证' if c['id'] == SELECTED_ID else '暂缓'
        rows.append((i, c['id'], c['name'], c['hypothesis'], pct(c['reach']), c['mid'], c['impact'],
                     c['confidence'], c['ease'], c['ice'], c['cost'], c['evidence'], decision))
    table(ws, '多候选版本独立假设与ICE评分排序（选定SV-02后做单变量A/B验证）',
          ['排名', '版本ID', '版本名称', '独立假设陈述', '覆盖率', '效应中值%', 'Impact', 'Confidence', 'Ease', 'ICE', '成本人天', '证据', '结论'],
          rows, [7, 9, 22, 58, 10, 11, 9, 12, 8, 8, 10, 16, 12])

    ws = wb.create_sheet('效应量估计')
    rows = [
        ('基线完成率p0', f"{st['pay']:,}/{st['expo']:,}={pct(st['p0'])}"),
        ('基线放弃率q0', f"1-p0={pct(st['q0'])}"),
        ('正价运费cohort放弃率', f"{st['pos_aband']:,}/{st['pos_expo']:,}={pct(st['pos_aband_rate'])}"),
        ('免邮cohort放弃率', pct(st['free_aband_rate'])),
        ('观察性差距', f"{pct(st['cohort_gap'])}（{st['cohort_gap']*100:.2f}pp，非因果）"),
        ('正价cohort放弃事件占比', f"{st['pos_aband']:,}/{st['aband']:,}={pct(st['pos_share_aband'])}"),
        ('cohort内效应假设', pct(st['within_effect'], 1)),
        ('全量预期效应', f"{pct(st['pos_share_aband'])}×{pct(st['within_effect'],1)}={pct(st['expected_rel'])}"),
        ('MDE', '4.00%相对放弃率下降；低于预期4.38%，且具商业意义'),
        ('MDE对应完成率', f"p1=1-{pct(st['q0'])}×(1-4.00%)={pct(st['p1'])}；绝对提升{st['delta']*100:.2f}pp"),
        ('预期完成率', f"p0+q0×4.38%={pct(st['expected_p1'])}（敏感性参照，不用于样本量）"),
    ]
    table(ws, 'SV-02效应量估计：结算放弃率基线+cohort贡献+历史证据三角', ['项目', '数值/公式'], rows, [28, 100])

    ws = wb.create_sheet('样本量与分流惩罚')
    rows = [
        ('参数', 'α=0.05双侧；power=80%；z0.975=1.960；z0.80=0.842'),
        ('n/臂', f"ceil({st['n_float']:.3f})={st['n_per_arm']:,}会话"),
        ('两臂总样本', f"2×{st['n_per_arm']:,}={st['total_two_arm']:,}会话"),
        ('日均合格流量T', f"{st['daily_t']:.3f}会话/日"),
    ]
    for s in st['scenarios']:
        rows.append((f"K={s['k']}个测试版本", f"{s['arms']}臂等分；单臂日流量{s['arm_daily']:.1f}；原始{s['raw']:.2f}天→{s['days']}天；惩罚{s['penalty']:.1f}×；单臂流量较两臂少{pct(s['per_arm_loss'],1)}"))
    table(ws, '样本量推导与多版本分流惩罚（不含多重性校正）', ['项目', '计算结果'], rows, [24, 118])
    ws = wb.create_sheet('多重性敏感性')
    rows = [(f"K={m['k']}", f"Bonferroni α={m['alpha']:.4f}；n/臂{m['n']:,}；原始{m['raw']:.2f}天→{m['days']}天；{'≤21天可行' if m['days'] <= 21 else '>21天不可行'}")
            for m in st['multiplicity']]
    table(ws, '若同时检验多版本的Bonferroni敏感性（正式方案不采用）', ['场景', '结果'], rows, [12, 110])

    sel = [c for c in CANDIDATES if c['id'] == SELECTED_ID][0]
    ws = wb.create_sheet('实验假设书')
    rows = [
        ('假设陈述', '若结算页将运费构成明细默认折叠为一行总运费，并保留“查看明细”展开入口，则结算放弃率下降，因为费用认知负荷与运费惊吓感下降。'),
        ('自变量', sel['variable']),
        ('因变量', '运费模块曝光会话→同会话支付成功完成率；放弃率=1-完成率'),
        ('主指标', f"完成率从{pct(st['p0'])}提升至≥{pct(st['p1'])}（MDE=4.00%相对放弃下降）"),
        ('护栏指标', 'AOV下降≤1.0%；结算错误率上升≤0.2pp；运费客服咨询率上升≤10%；p75渲染耗时上升≤150ms'),
        ('分流', f"对照50%/SV-02 50%；单臂需求{st['n_per_arm']:,}；两臂总需求{st['total_two_arm']:,}"),
        ('窗口', '2025-12-08~2025-12-14共7天；避开双11/黑五/圣诞峰值'),
        ('判定规则', '双侧z检验α=0.05；达到样本量前不得 peeking 决策；结束后同时检查护栏'),
        ('边界', '费用金额、免邮门槛、配送承诺、支付按钮与页面品牌视觉均不得改变'),
    ]
    table(ws, '选定版本SV-02实验假设书', ['要素', '内容'], rows, [18, 118])

    ws = wb.create_sheet('边界判例')
    table(ws, '边界判例判定（防止把多变量/价格变量/低效应/日历污染误纳入实验）', ['案例ID', '提议内容', '判定'], BOUNDARY, [9, 66, 76])

    ws = wb.create_sheet('排期与护栏')
    rows = [
        ('2025-12-01~12-05', '支付按钮实验收尾；冻结本实验启动'),
        ('2025-12-06~12-07', 'QA与埋点校验：曝光/展开/支付成功/错误事件齐全'),
        ('2025-12-08~12-14', 'SV-02单变量A/B验证，50/50分流，7天'),
        ('2025-12-15', '统计复核+护栏复核；圣诞节前不放量'),
        ('2025-12-16', '输出决策：显著且护栏通过→节后灰度；不显著→归档学习；护栏失败→回滚'),
    ]
    table(ws, '排期、监控与回滚触发', ['日期', '动作/门槛'], rows, [24, 110])

    ws = wb.create_sheet('口径说明')
    rows = [
        ('完成率', '同会话支付成功÷运费模块曝光会话；分母不含员工/QA/机器人'),
        ('放弃率', '1-完成率；MDE是相对放弃率下降'),
        ('样本量', 'n/臂=(z0.975+z0.80)^2×[p0(1-p0)+p1(1-p1)]/(p1-p0)^2；向上取整'),
        ('多版本分流', 'K个测试版本+1对照等分；单臂日流量=T/(K+1)；惩罚=(K+1)/2'),
        ('ICE', 'Impact×Confidence×Ease；平分先比Impact再比成本；本题无平分'),
        ('数据边界', '运费金额与免邮门槛不变；所有费用仍须可展开查看，不得隐藏'),
    ]
    table(ws, '口径说明与复算公式', ['项目', '口径'], rows, [18, 118])
    save(wb, os.path.join(DEL, '结算页运费模板简化实验假设书.xlsx'))


def validate_spec_text():
    path = os.path.join(HERE, 'spec.json')
    if not os.path.exists(path):
        return
    text = open(path, encoding='utf-8').read()
    required = ['66,800', '30,594', '45.80%', '54.20%', '4.00%', '47.97%', '8,313',
                '16,626', '7天', 'SV-02', '4.38%', '2.5×']
    missing = [x for x in required if x not in text]
    assert not missing, f'spec.json 与重算数字不一致，缺: {missing}'


def main():
    st = compute()
    validate_spec_text()
    build_att1()
    build_att2(st)
    build_att3()
    build_att4()
    build_att5()
    build_deliverable(st)
    out = dict(
        tid=TID, baseline_date=BASE_DATE, data_window=f'{DATA_START.isoformat()}~{DATA_END.isoformat()}',
        exposure=st['expo'], payment_success=st['pay'], abandonment=st['aband'],
        completion_rate=round(st['p0'], 6), abandonment_rate=round(st['q0'], 6),
        mde_relative_abandonment=MDE_REL_ABANDON, target_completion=round(st['p1'], 6),
        absolute_completion_delta=round(st['delta'], 6), z_alpha=round(st['za'], 6), z_power=round(st['zp'], 6),
        n_per_arm=st['n_per_arm'], total_two_arm=st['total_two_arm'], daily_traffic=round(st['daily_t'], 3),
        scenarios=st['scenarios'], multiplicity=st['multiplicity'], ice=st['ice'], selected=st['selected'],
        positive_fee_exposure=st['pos_expo'], positive_fee_abandonment=st['pos_aband'],
        positive_fee_abandonment_rate=round(st['pos_aband_rate'], 6),
        free_abandonment_rate=round(st['free_aband_rate'], 6), cohort_gap_pp=round(st['cohort_gap'] * 100, 2),
        positive_fee_share_of_abandonment=round(st['pos_share_aband'], 6),
        within_cohort_effect=st['within_effect'], expected_overall_relative_effect=round(st['expected_rel'], 6),
        expected_completion=round(st['expected_p1'], 6), test_window=f'{TEST_START.isoformat()}~{TEST_END.isoformat()}',
    )
    with open(os.path.join(HERE, 'stats.json'), 'w', encoding='utf-8') as f:
        json.dump(out, f, ensure_ascii=False, indent=1)
    print('write stats.json', os.path.getsize(os.path.join(HERE, 'stats.json')))


if __name__ == '__main__':
    main()
