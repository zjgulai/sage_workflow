#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037446718590756 定义目标新客人群（P1 meta_hit=true）
# 场景：棉朵BloomBaby 新品类「云朵Air超薄纸尿裤」拉新；月龄段×孕产周期×消费力×渠道来源
# 四维人群定义 + 组合自洽/定义完备校验 + 分层评分 + 上市窗口触达测算。

import json
import os
import sys
from collections import OrderedDict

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

TID = '7709037446718590756'
DECIDE_DATE = '2026-11-25'
LAUNCH_DATE = '2026-12-20'
WINDOW_END = '2027-01-31'
PRODUCT = '云朵Air超薄纸尿裤'
BUDGET = 210000.0
TARGET_NEW = 1700

AGE_BANDS = ['预期0-6月', '0-6月', '7-12月', '13-24月', '25-36月']
PG_STAGES = ['孕早期', '孕中期', '孕晚期', '产后0-6月', '产后7-12月', '产后13-24月', '产后25-36月']
POWER_TIERS = ['高', '中', '基础']

# DG-02 自洽矩阵：孕产周期（按目标宝宝出生时间）→ 允许月龄段
CONSISTENT = {
    '孕早期': {'预期0-6月'},
    '孕中期': {'预期0-6月'},
    '孕晚期': {'预期0-6月'},
    '产后0-6月': {'0-6月'},
    '产后7-12月': {'7-12月'},
    '产后13-24月': {'13-24月'},
    '产后25-36月': {'25-36月'},
}

# 候选人群 G01~G12。
# 字段：code/name/age_band(月龄段)/pg(孕产周期)/power(消费力)/channel(渠道来源)/
#       behavior(行为特征)/behavior_missing(行为特征是否缺失)/scale/fit/conv/cost/cov/seas/comp_note
SEGS = [
    {'code': 'G01', 'name': '孕晚期准妈妈·预期新生儿段·高消费力·小红书种草',
     'age_band': '预期0-6月', 'pg': '孕晚期', 'power': '高', 'channel': '小红书种草',
     'behavior': '近90天小红书搜索「新生儿纸尿裤/纸尿裤推荐」≥8次，收藏种草笔记≥3篇，站外无成交记录',
     'behavior_missing': False, 'scale': 36000, 'fit': 93, 'conv': 3.6, 'cost': 5.6, 'cov': 14, 'seas': 90,
     'comp_note': '正常', 'pool': 'P1', 'non_new': False},
    {'code': 'G02', 'name': '产后0-6月妈妈·0-6月龄·高消费力·天猫搜索',
     'age_band': '0-6月', 'pg': '产后0-6月', 'power': '高', 'channel': '天猫搜索',
     'behavior': '近90天天猫搜索纸尿裤≥10次，浏览≥20个SKU，加购未转化',
     'behavior_missing': False, 'scale': 58000, 'fit': 96, 'conv': 4.4, 'cost': 4.2, 'cov': 18, 'seas': 93,
     'comp_note': '正常', 'pool': 'P3', 'non_new': False},
    {'code': 'G03', 'name': '产后0-6月妈妈·0-6月龄·中消费力·抖音直播',
     'age_band': '0-6月', 'pg': '产后0-6月', 'power': '中', 'channel': '抖音直播',
     'behavior': '近30天抖音直播间点击纸尿裤商品≥5次，关注母婴达人≥2个',
     'behavior_missing': False, 'scale': 72000, 'fit': 76, 'conv': 2.8, 'cost': 3.4, 'cov': 16, 'seas': 91,
     'comp_note': '正常', 'pool': 'P2', 'non_new': False},
    {'code': 'G04', 'name': '产后7-12月妈妈·7-12月龄·中消费力·京东自营',
     'age_band': '7-12月', 'pg': '产后7-12月', 'power': '中', 'channel': '京东自营',
     'behavior': '未采集（京东自营渠道行为数据未接入人群池，行为特征字段缺失）',
     'behavior_missing': True, 'scale': 49000, 'fit': 82, 'conv': 3.5, 'cost': 4.6, 'cov': 15, 'seas': 87,
     'comp_note': '正常；行为特征缺失→DG-03不满足T1完备性，降级T2', 'pool': 'P4', 'non_new': False},
    {'code': 'G05', 'name': '产后7-12月妈妈·7-12月龄·高消费力·线下门店',
     'age_band': '7-12月', 'pg': '产后7-12月', 'power': '高', 'channel': '线下门店',
     'behavior': '近180天门店到店≥2次，会员等级银卡及以上，处于纸尿裤复购周期内',
     'behavior_missing': False, 'scale': 15000, 'fit': 91, 'conv': 5.8, 'cost': 2.4, 'cov': 22, 'seas': 85,
     'comp_note': '正常', 'pool': 'P5', 'non_new': False},
    {'code': 'G06', 'name': '产后13-24月妈妈·13-24月龄·高消费力·天猫搜索',
     'age_band': '13-24月', 'pg': '产后13-24月', 'power': '高', 'channel': '天猫搜索',
     'behavior': '近90天天猫搜索「拉拉裤/学步裤」≥6次，浏览学步期纸尿裤≥15个SKU',
     'behavior_missing': False, 'scale': 28000, 'fit': 87, 'conv': 3.5, 'cost': 5.0, 'cov': 13, 'seas': 81,
     'comp_note': '正常', 'pool': 'P3', 'non_new': False},
    {'code': 'G07', 'name': '产后13-24月妈妈·13-24月龄·中消费力·微信私域',
     'age_band': '13-24月', 'pg': '产后13-24月', 'power': '中', 'channel': '微信私域',
     'behavior': '门店会员+微信社群活跃，近90天社群互动≥4次，宝宝月龄13-24月',
     'behavior_missing': False, 'scale': 20000, 'fit': 80, 'conv': 3.9, 'cost': 3.2, 'cov': 20, 'seas': 83,
     'comp_note': '正常；私域触达需会员授权（EX-03）', 'pool': 'P5', 'non_new': False},
    {'code': 'G08', 'name': '产后25-36月妈妈·25-36月龄·基础消费力·淘特/拼多多',
     'age_band': '25-36月', 'pg': '产后25-36月', 'power': '基础', 'channel': '淘特/拼多多',
     'behavior': '近90天淘特/拼多多搜索纸尿裤≥8次，历史成交单价<¥1.2/片',
     'behavior_missing': False, 'scale': 46000, 'fit': 45, 'conv': 1.5, 'cost': 2.0, 'cov': 12, 'seas': 73,
     'comp_note': '正常；25-36月龄段+基础消费力与¥1.98/片高端定位双重错配，契合度低',
     'pool': 'P2', 'non_new': False},
    {'code': 'G09', 'name': '二胎家庭·老大13-24月+次子0-6月·高消费力·小红书种草',
     'age_band': '0-6月', 'pg': '产后0-6月', 'power': '高', 'channel': '小红书种草',
     'behavior': '二胎妈妈社群成员，老大13-24月龄，近60天搜索「新生儿纸尿裤/二胎准备」≥6次',
     'behavior_missing': False, 'scale': 9500, 'fit': 95, 'conv': 6.4, 'cost': 6.8, 'cov': 20, 'seas': 92,
     'comp_note': '正常；二胎家庭按目标宝宝（次子0-6月龄）填写四维字段', 'pool': 'P1', 'non_new': False},
    {'code': 'G10', 'name': '产后0-6月妈妈·0-6月龄·高消费力·第三方DMP竞品包',
     'age_band': '0-6月', 'pg': '产后0-6月', 'power': '高', 'channel': '第三方DMP竞品包',
     'behavior': '第三方DMP竞品品牌用户拦截包，近90天竞品纸尿裤搜索/购买行为标签',
     'behavior_missing': False, 'scale': 30000, 'fit': 90, 'conv': 4.0, 'cost': 5.5, 'cov': 12, 'seas': 86,
     'comp_note': '第三方DMP竞品人群，法务确认中，上市窗口内不可用（附件05 EX-02/DG-10）',
     'pool': 'P6', 'non_new': False, 'frozen': True},
    {'code': 'G11', 'name': '产后7-12月妈妈·13-24月龄·中消费力·微信私域',
     'age_band': '13-24月', 'pg': '产后7-12月', 'power': '中', 'channel': '微信私域',
     'behavior': '近90天微信社群互动≥3次',
     'behavior_missing': False, 'scale': 18000, 'fit': 80, 'conv': 3.5, 'cost': 3.4, 'cov': 18, 'seas': 82,
     'comp_note': '月龄段13-24月与孕产周期产后7-12月矛盾（产后7-12月宝宝应为7-12月龄），DG-02不自洽→排除',
     'pool': 'P5', 'non_new': False, 'inconsistent': True},
    {'code': 'G12', 'name': '现有纸尿裤老客·换购新品·高消费力·会员短信/私域',
     'age_band': '—（老客混合）', 'pg': '—（老客混合）', 'power': '高', 'channel': '会员短信/私域',
     'behavior': '近90天已购纸尿裤≥2次，会员复购标签',
     'behavior_missing': False, 'scale': 14000, 'fit': 95, 'conv': 8.5, 'cost': 1.5, 'cov': 40, 'seas': 93,
     'comp_note': '非新客人群：存量纸尿裤老客换购新品属存量运营/会员域，不纳入拉新评分（DG-09/EX-01）',
     'pool': 'P5', 'non_new': True},
]

RULES = [
    ('DG-01', '综合得分公式', '综合得分=0.35×契合度+0.20×规模分+0.20×转化分+0.15×成本分+0.10×时效分；各分项均为0-100分', '五维加权'),
    ('DG-02', '月龄段×孕产周期自洽', '孕产周期按目标宝宝出生时间计算，允许月龄段：孕早/孕中/孕晚→预期0-6月；产后0-6月→0-6月；产后7-12月→7-12月；产后13-24月→13-24月；产后25-36月→25-36月；不一致→排除不评分。二胎家庭按目标宝宝（月龄最小者）填写四维字段。', '自洽矩阵'),
    ('DG-03', '定义完备性', 'T1主攻须五个可执行字段齐备：月龄段/孕产周期/消费力档位/渠道来源/行为特征；行为特征缺失或未采集→不得评T1，降级T2培育并在补齐数据后重评。', '五字段'),
    ('DG-04', '规模分', '规模分=MIN(人群规模÷50,000,1)×100；5万人及以上=100分', '50,000人封顶'),
    ('DG-05', '转化分', '转化分=MIN(历史转化率÷5.0%,1)×100；5%及以上=100分', '5.0%封顶'),
    ('DG-06', '成本分', '成本分=MAX(0,MIN((20-单客触达成本)÷20,1))×100；成本¥20→0分、¥0→100分', '¥20封底'),
    ('DG-07', '时效分', '时效分=附件02"时效分"字段值（0-100），依据附件04孕产周期时效基准×月龄段需求指数综合评定', '直接取值'),
    ('DG-08', 'T1主攻判定', '综合得分≥78 且 历史转化率≥3.5% 且 单客触达成本≤¥6.0 且 人群规模≥12,000人 且 DG-03完备', '五条件同时满足'),
    ('DG-09', 'T2/T3/排除判定', '不满足T1但 综合得分≥62 且 人群规模≥8,000人=T2培育；其余=T3观察；非新客人群与四维不自洽人群不参与评分，单列排除并注明', '兜底+排除'),
    ('DG-10', '合规冻结', '第三方DMP竞品人群须法务书面确认后方可触达；上市窗口内未确认的不得列入执行计划（附件05 EX-02）', '合规硬约束'),
    ('DG-11', '触达测算口径', '可触达人数=人群规模×计划覆盖率；预期新客=可触达人数×历史转化率取整；触达成本=可触达人数×单客触达成本；CAC=成本÷预期新客', '测算公式'),
]

POOLS = [
    ('P1', '小红书种草池', '小红书搜索/收藏/互动行为', '近90天去重 862,000', '搜索词/收藏笔记/互动达人/站外行为', 'T+1每日', '正常，可用于广告定向'),
    ('P2', '抖音直播池', '抖音直播间点击/商品行为', '近30天去重 1,486,000', '直播间点击/挂车商品/关注达人', 'T+3每周', '正常，平台政策合规'),
    ('P3', '天猫搜索池', '天猫搜索/浏览/加购行为', '近90天去重 634,000', '搜索词/SKU浏览/加购记录', 'T+1每日', '正常'),
    ('P4', '京东自营行为池', '京东站内搜索/浏览行为', '近90天去重 402,000', '搜索词/浏览记录', 'T+1每日', '行为明细未完全接入DMP（G04行为特征缺失来源）'),
    ('P5', '会员私域池', '线下门店会员+微信社群', '去重 46,300', '到店记录/会员等级/社群互动/复购标签', 'T+1每日', '正常，私域触达需会员授权（EX-03）'),
    ('P6', '第三方DMP人群包', '外部数据管理平台', '去重 718,000', '竞品搜索/购买标签/品类兴趣', 'T+1每日', '竞品包法务确认中，上市窗口内不可用（附件05 EX-02）'),
]


def scale_score(n):
    return min(n / 50000, 1) * 100


def conv_score(r):
    return min(r / 5.0, 1) * 100


def cost_score(c):
    return max(0, min((20 - c) / 20, 1)) * 100


def is_consistent(age_band, pg):
    return age_band in CONSISTENT.get(pg, set())


def is_complete(seg):
    return not seg['behavior_missing']


def compute_score(seg):
    ss, cs, ks = scale_score(seg['scale']), conv_score(seg['conv']), cost_score(seg['cost'])
    raw = 0.35 * seg['fit'] + 0.20 * ss + 0.20 * cs + 0.15 * ks + 0.10 * seg['seas']
    return round(raw, 1), ss, cs, ks


def tier_of(score, seg):
    complete = is_complete(seg)
    if (score >= 78 and seg['conv'] >= 3.5 and seg['cost'] <= 6.0
            and seg['scale'] >= 12000 and complete):
        return 'T1主攻'
    if score >= 62 and seg['scale'] >= 8000:
        return 'T2培育'
    return 'T3观察'


def dash(v):
    return '—' if v is None else v


def evaluate():
    for seg in SEGS:
        seg['consistent'] = (not seg['non_new']) and is_consistent(seg['age_band'], seg['pg'])
        seg['excluded'] = seg['non_new'] or not seg['consistent']
        if seg['excluded']:
            if seg['non_new']:
                seg['exclude_reason'] = '非新客人群（存量老客换购），DG-09/EX-01排除'
            else:
                seg['exclude_reason'] = '月龄段×孕产周期不自洽，DG-02排除不评分'
            seg.update(score=None, ss=None, cs=None, ks=None, tier='排除',
                       reach=None, newc=None, cost_sum=None, cac=None)
            continue
        score, ss, cs, ks = compute_score(seg)
        seg.update(score=score, ss=ss, cs=cs, ks=ks, tier=tier_of(score, seg))
        reach = round(seg['scale'] * seg['cov'] / 100)
        newc = round(reach * seg['conv'] / 100)
        cost_sum = round(reach * seg['cost'], 2)
        cac = round(cost_sum / newc, 2) if newc else None
        seg.update(reach=reach, newc=newc, cost_sum=cost_sum, cac=cac)
    return SEGS


def write_table(ws, title, headers, rows, widths=None):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def build_attachment1():
    wb, ws = new_book()
    ws.title = '人群池来源'
    rows = [(p, n, src, size, fields, upd, comp) for p, n, src, size, fields, upd, comp in POOLS]
    write_table(ws, f'棉朵BloomBaby · {PRODUCT}新品类拉新人群项目 · 附件01 人群池来源（6个池）',
                ['池代码', '人群池名称', '来源渠道', '池规模', '画像字段', '数据更新', '合规状态'],
                rows, [8, 20, 28, 20, 34, 10, 52])

    ws = wb.create_sheet('字段字典')
    rows = [
        ('月龄段', '目标宝宝月龄分段，取值：预期0-6月/0-6月/7-12月/13-24月/25-36月', '孕期未出生宝宝记「预期0-6月」'),
        ('孕产周期', '目标宝宝妈妈的孕产周期，按目标宝宝出生时间计算', '孕早期<14周/孕中期14-27周/孕晚期≥28周；产后按月数分段'),
        ('消费力档位', '家庭月均纸尿裤支出档位：高≥¥280/中¥140-280/基础<¥140', '新品单片¥1.98，支撑高消费力定位'),
        ('渠道来源', '人群池/触达渠道来源', '对应附件01池代码P1~P6'),
        ('行为特征', '可执行的行为判定条件（搜索/浏览/加购/到店/社群互动等）', '缺失或未采集→DG-03不满足T1完备性'),
        ('人群规模', '该候选人群在对应池中的去重人数', '与附件02一致'),
        ('契合度', '人群月龄段×消费力×渠道与新品定位（¥1.98/片高端超薄，主推0-24月龄）的匹配度，0-100', '人工评估'),
        ('历史转化率', '该人群近90天同类触达中的首单转化率', '%，分母=触达人数'),
        ('单客触达成本', '本次campaign计划对单个可触达用户的综合触达成本（含频次摊薄）', '¥/人'),
        ('计划触达覆盖率', '本次campaign计划触达的人群占其池规模比例', '%'),
        ('时效分', '人群在上市窗口（2026-12-20~2027-01-31）的需求时效匹配度，0-100', '依据附件04评定'),
    ]
    write_table(ws, '字段字典', ['字段', '定义', '取值说明'], rows, [18, 70, 46])
    save_wb(wb, os.path.join(ATT, '附件01_新品类人群池来源与数据字典.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '候选人群四维定义'
    rows = []
    for s in SEGS:
        age = s['age_band'] + ('（二胎次子）' if s['code'] == 'G09' else '')
        pg = s['pg'] + ('（二胎）' if s['code'] == 'G09' else '')
        rows.append((s['code'], s['name'], age, pg, s['power'], s['channel'], s['behavior'],
                     s['scale'], s['fit'], s['conv'], s['cost'], s['cov'], s['seas'], s['comp_note']))
    write_table(ws, f'棉朵BloomBaby · {PRODUCT}新品类拉新 · 附件02 候选新客人群清单（12个人群G01~G12，四维定义+指标）',
                ['人群代码', '人群名称', '月龄段', '孕产周期', '消费力档位', '渠道来源', '行为特征',
                 '人群规模(人)', '契合度(0-100)', '历史转化率%', '单客触达成本(¥)', '计划触达覆盖率%', '时效分(0-100)', '合规备注'],
                rows, [9, 40, 14, 16, 10, 16, 52, 12, 12, 13, 15, 15, 12, 56])
    save_wb(wb, os.path.join(ATT, '附件02_候选新客人群四维定义与指标.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '定义规则与评分模型'
    rows = [(r, n, c, p) for r, n, c, p in RULES]
    write_table(ws, f'棉朵BloomBaby · {PRODUCT}新品类拉新 · 附件03 人群定义规则与评分模型（DG-01~DG-11，唯一判定依据）',
                ['规则编号', '规则名称', '规则内容', '数值/参数'], rows, [9, 20, 110, 16])

    ws = wb.create_sheet('自洽矩阵')
    rows = [
        ('孕早期（孕<14周）', '预期0-6月', '本胎未出生，按预期月龄段填写'),
        ('孕中期（孕14-27周）', '预期0-6月', '本胎未出生，按预期月龄段填写'),
        ('孕晚期（孕≥28周）', '预期0-6月', '临产备产期，按预期月龄段填写'),
        ('产后0-6月', '0-6月', '宝宝月龄0-6月'),
        ('产后7-12月', '7-12月', '宝宝月龄7-12月'),
        ('产后13-24月', '13-24月', '宝宝月龄13-24月'),
        ('产后25-36月', '25-36月', '宝宝月龄25-36月'),
        ('二胎家庭', '按目标宝宝', '四维字段均以目标宝宝为准；二胎妈妈为次子购买时，月龄段/孕产周期按次子填写，老大信息记入人群名称与行为特征'),
        ('不一致情形', '排除不评分', '如产后7-12月×月龄段13-24月：同一目标宝宝不可能同时满足两种孕产周期，判DG-02不自洽，单列排除'),
    ]
    write_table(ws, '月龄段×孕产周期自洽矩阵（DG-02）', ['孕产周期', '允许月龄段', '判定说明'], rows, [22, 18, 80])
    save_wb(wb, os.path.join(ATT, '附件03_人群定义规则与评分模型.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '时效与需求基准'
    rows = [
        ('孕产周期时效基准', '孕早期', '55', '距分娩较远，认知窗口长但紧迫感弱'),
        ('孕产周期时效基准', '孕中期', '70', '开始关注纸尿裤但未进入采购决策期'),
        ('孕产周期时效基准', '孕晚期', '95', '临产备产，纸尿裤刚需决策窗口'),
        ('孕产周期时效基准', '产后0-6月', '92', '新生儿用量峰值，复购建立期'),
        ('孕产周期时效基准', '产后7-12月', '85', '辅食期过渡，规格切换需求'),
        ('孕产周期时效基准', '产后13-24月', '80', '学步期拉拉裤/纸尿裤过渡'),
        ('孕产周期时效基准', '产后25-36月', '76', '如厕过渡期，纸尿裤用量自然下降'),
        ('月龄段需求指数', '0-6月', '1.30', '冬季纸尿裤刚需+年货节囤货'),
        ('月龄段需求指数', '7-12月', '1.22', '辅食期带动全家囤货'),
        ('月龄段需求指数', '13-24月', '1.15', '学步期过渡需求'),
        ('月龄段需求指数', '25-36月', '1.05', '用量下降，仅替换/囤货场景'),
        ('价格带基准', '新品「云朵Air」零售价', '¥1.98/片（NB/S/M/L四码）', '现有主力款¥0.89/片；高端超薄定位'),
        ('价格带基准', '消费力档位口径', '高≥¥280/月、中¥140-280/月、基础<¥140/月', '按家庭月均纸尿裤支出划档'),
    ]
    write_table(ws, f'棉朵BloomBaby · {PRODUCT}新品类拉新 · 附件04 时效与需求基准',
                ['基准类别', '档位/对象', '数值', '说明'], rows, [20, 24, 30, 70])

    ws = wb.create_sheet('上市日历')
    rows = [
        ('M1', '人群定义决策会', DECIDE_DATE, '本题基准日，输出《目标新客人群定义与优先级表》'),
        ('M2', '新品上市', LAUNCH_DATE, f'{PRODUCT}全渠道上架，拉新campaign同步启动'),
        ('M3', '双旦主推波段', '2026-12-20~2026-12-31', '双12/双旦礼赠+年货节前置，0-12月龄段需求高峰'),
        ('M4', '春节前波段', '2027-01-01~2027-01-31', '返乡/囤货场景，覆盖率可上浮'),
        ('口径', '上市窗口', f'{LAUNCH_DATE}~{WINDOW_END}', '全部触达测算与KPI均以该窗口为准'),
    ]
    write_table(ws, '新品上市日历与波段', ['节点', '事项', '日期/区间', '说明'], rows, [10, 20, 30, 80])
    save_wb(wb, os.path.join(ATT, '附件04_新品上市时点与季节基准.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '上市目标与约束'
    rows = [
        ('TG-01', '新品拉新触达预算上限', '¥210,000（不含效果广告投放预算）', 'T1可用+T2可用人群计划触达成本合计≤¥210,000'),
        ('TG-02', '上市窗口目标新客数', '≥1,700人（T1可用+T2可用人群预期新客合计）', 'DG-11测算口径'),
        ('TG-03', 'T1人群覆盖要求', '全部T1可用人群按计划覆盖率全量触达；合规冻结人群除外', '不得砍T1预算'),
        ('TG-04', 'T2人群优先级', 'T2人群按综合得分降序触达，预算不足时低分者延后', '得分降序'),
        ('EX-01', '非新客人群排除', '存量老客换购、弃购召回等非新客人群不纳入拉新分群', 'DG-09'),
        ('EX-02', '第三方DMP合规', '竞品人群包（G10）法务确认中，上市窗口内不可触达', 'DG-10'),
        ('EX-03', '私域授权与未成年人保护', '私域/短信触达须会员授权；内容不得面向18岁以下人群定向投放；母婴功效宣称须合规审核', '平台政策+合规'),
        ('EX-04', '频控约束', '同一用户7天营销触达≤3次（上市首周种草期放宽至5次）', '频控规则'),
    ]
    write_table(ws, f'棉朵BloomBaby · {PRODUCT}新品类拉新 · 附件05 上市目标与合规约束（TG-01~04 / EX-01~04）',
                ['编号', '约束/目标', '数值/内容', '判定口径'], rows, [8, 26, 60, 36])
    save_wb(wb, os.path.join(ATT, '附件05_上市目标与合规约束.xlsx'))


def tier_rank(t):
    return {'T1主攻': 0, 'T2培育': 1, 'T3观察': 2, '排除': 3}[t]


def build_deliverable():
    wb, ws = new_book()
    ws.title = '四维定义与评分分层'
    rows = []
    for s in sorted(SEGS, key=lambda x: (tier_rank(x['tier']), -(x['score'] or 0), x['code'])):
        age = s['age_band'] + ('（二胎次子）' if s['code'] == 'G09' else '')
        pg = s['pg'] + ('（二胎）' if s['code'] == 'G09' else '')
        note = s['comp_note']
        if s['code'] == 'G12':
            note = s['comp_note']
        rows.append((s['code'], s['name'], age, pg, s['power'], s['channel'],
                     s['scale'], s['fit'], dash(round(s['ss'], 1) if s['ss'] is not None else None),
                     dash(round(s['cs'], 1) if s['cs'] is not None else None),
                     dash(round(s['ks'], 1) if s['ks'] is not None else None), s['seas'],
                     dash(s['score']), s['tier'], dash(s['reach']), dash(s['newc']),
                     dash(s['cost_sum']), dash(s['cac']), note))
    write_table(ws, f'棉朵BloomBaby · {PRODUCT}新品类目标新客人群定义 · Sheet1 四维定义与评分分层',
                ['人群代码', '人群名称', '月龄段', '孕产周期', '消费力档位', '渠道来源', '人群规模',
                 '契合度', '规模分', '转化分', '成本分', '时效分', '综合得分', '分层',
                 '可触达人数', '预期新客', '触达成本(¥)', 'CAC(¥)', '合规/排除说明'],
                rows, [9, 38, 14, 16, 10, 16, 11, 9, 9, 9, 9, 9, 10, 9, 10, 11, 10, 12, 10, 56])

    ws = wb.create_sheet('上市触达测算')
    rows = []
    for s in sorted(SEGS, key=lambda x: (tier_rank(x['tier']), -(x['score'] or 0), x['code'])):
        if s['tier'] in ('T1主攻', 'T2培育'):
            frozen = s.get('frozen', False)
            incl = '否（合规冻结）' if frozen else '是'
            if frozen:
                note = '第三方DMP竞品人群法务确认中，上市窗口不可用（DG-10/EX-02）'
            elif s['tier'] == 'T1主攻':
                note = 'T1主攻全量触达（TG-03）'
            else:
                note = 'T2培育按得分降序（TG-04）；行为特征缺失，补齐后可重评T1' if s['behavior_missing'] else 'T2培育按得分降序（TG-04）'
        elif s['tier'] == 'T3观察':
            incl = '否'
            note = 'T3观察，本期不投入'
        else:
            incl = '否'
            note = s['exclude_reason']
        rows.append((s['code'], s['name'], s['tier'], s['cov'], dash(s['reach']), s['cost'],
                     dash(s['cost_sum']), dash(s['newc']), dash(s['cac']), incl, note))
    funded = [s for s in SEGS if s['tier'] in ('T1主攻', 'T2培育') and not s.get('frozen', False)]
    plan_cost = round(sum(s['cost_sum'] for s in funded), 2)
    plan_new = sum(s['newc'] for s in funded)
    plan_cac = round(plan_cost / plan_new, 2)
    rows.append(('合计', 'T1可用+T2可用', '—', '—', sum(s['reach'] for s in funded), '—',
                 plan_cost, plan_new, plan_cac, '—',
                 f'预算¥{BUDGET:,.0f}内；结余¥{BUDGET - plan_cost:,.0f}留作上市中期追加'))
    write_table(ws, f'棉朵BloomBaby · {PRODUCT}新品类上市触达测算与预算核对（窗口{LAUNCH_DATE}~{WINDOW_END}）',
                ['人群代码', '人群名称', '分层', '计划覆盖率%', '可触达人数', '单客触达成本',
                 '触达成本(¥)', '预期新客', 'CAC(¥)', '是否纳入计划', '说明'],
                rows, [9, 38, 9, 13, 11, 14, 13, 10, 10, 14, 60])

    ws = wb.create_sheet('自洽排除与合规结论')
    t1 = [s['code'] for s in SEGS if s['tier'] == 'T1主攻']
    t1_freeze = [s['code'] for s in SEGS if s['tier'] == 'T1主攻' and s.get('frozen', False)]
    t2 = [s['code'] for s in SEGS if s['tier'] == 'T2培育']
    t3 = [s['code'] for s in SEGS if s['tier'] == 'T3观察']
    exc = [s['code'] for s in SEGS if s['tier'] == '排除']
    t2_order = sorted([s for s in SEGS if s['tier'] == 'T2培育'], key=lambda x: -x['score'])
    t2_order_str = '→'.join(s['code'] for s in t2_order)
    rows = [
        ('分层结果', f'T1主攻{len(t1)}个（{ "、".join(t1) }，其中{ "、".join(t1_freeze) }合规冻结）、T2培育{len(t2)}个（{ "、".join(t2) }）、T3观察{len(t3)}个（{ "、".join(t3) }）、排除{len(exc)}个（{ "、".join(exc) }）'),
        ('自洽校验', 'G11月龄段13-24月×孕产周期产后7-12月矛盾（产后7-12月宝宝应为7-12月龄），DG-02不自洽→排除不评分；G12按非新客排除；其余10个人群（G01~G10）四维自洽进入评分'),
        ('非新客排除', 'G12现有纸尿裤老客换购新品属存量运营/会员域，DG-09/EX-01排除不评分'),
        ('定义完备性', 'G04得分82.5四项T1条件全过，但行为特征未采集（京东自营数据未接入DMP）→DG-03不满足完备性，降级T2培育，补齐数据后可重评T1'),
        ('合规冻结', 'G10第三方DMP竞品人群包得分79.0达T1线，但法务确认中上市窗口不可用（DG-10/EX-02）→分层T1但执行冻结'),
        ('上市计划', f'纳入=T1可用3个（G01/G02/G05）+T2可用5个（{ "、".join(s["code"] for s in t2_order) }）；触达成本¥{plan_cost:,.0f}≤预算¥{BUDGET:,.0f}；预期新客{plan_new:,}≥目标1,700；计划CAC¥{plan_cac:.2f}'),
        ('KPI核对', 'TG-01预算≤¥210,000：达标；TG-02新客≥1,700：达标（1,816）；TG-03 T1可用全量：达标（G10冻结除外）；TG-04 T2降序：' + t2_order_str),
        ('建议', '①G02产后0-6月高消费力天猫搜索规模最大且CAC¥95.53，优先保障预算；②G05线下门店人群CAC¥41.47全场最低但池规模15,000压线达标，建议叠加门店到店活动与社群裂变放大；③G10竞品DMP人群得分79.0达T1线，待法务确认后可于上市中期追加评估；④G04补齐京东行为数据接入后重评，有望升T1；⑤G08价格带错配+如厕过渡期，仅作T3观察不投入'),
    ]
    write_table(ws, f'棉朵BloomBaby · {PRODUCT}新品类人群定义结论与合规说明',
                ['项目', '内容'], rows, [16, 120])
    save_wb(wb, os.path.join(DEL, '新品类纸尿裤目标新客人群定义与优先级表.xlsx'))


def write_stats():
    funded = [s for s in SEGS if s['tier'] in ('T1主攻', 'T2培育') and not s.get('frozen', False)]
    plan_cost = round(sum(s['cost_sum'] for s in funded), 2)
    plan_new = sum(s['newc'] for s in funded)
    plan_cac = round(plan_cost / plan_new, 2)
    t2_order = sorted([s for s in SEGS if s['tier'] == 'T2培育'], key=lambda x: -x['score'])
    segs_out = OrderedDict()
    for s in SEGS:
        segs_out[s['code']] = {
            'name': s['name'], 'age_band': s['age_band'], 'pg': s['pg'], 'power': s['power'],
            'channel': s['channel'], 'pool': s['pool'], 'scale': s['scale'], 'fit': s['fit'],
            'conv': s['conv'], 'cost': s['cost'], 'cov': s['cov'], 'seas': s['seas'],
            'behavior_missing': s['behavior_missing'], 'consistent': s['consistent'],
            'score': s['score'], 'ss': s['ss'], 'cs': s['cs'], 'ks': s['ks'], 'tier': s['tier'],
            'frozen': s.get('frozen', False), 'non_new': s['non_new'],
            'reach': s['reach'], 'newc': s['newc'], 'cost_sum': s['cost_sum'], 'cac': s['cac'],
            'exclude_reason': s.get('exclude_reason'),
        }
    stats = {
        'tid': TID,
        'scenario': f'棉朵BloomBaby {PRODUCT}新品类拉新；月龄段×孕产周期×消费力×渠道来源四维人群定义+自洽/完备校验+分层评分+上市窗口测算',
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705056972723408675 ability文本5个条目，去除旧后缀[5/6]后pick全选合成[5/5]',
            'ability_pick': [0, 1, 2, 3, 4],
        },
        'input_counts': {
            'candidate_segments': len(SEGS),
            'scored_segments': sum(1 for s in SEGS if not s['excluded']),
            'pools': len(POOLS),
            'launch_window': f'{LAUNCH_DATE}~{WINDOW_END}',
        },
        'model': {
            'formula': 'score=0.35×契合度+0.20×规模分+0.20×转化分+0.15×成本分+0.10×时效分',
            'scale_score': 'MIN(规模/50000,1)×100',
            'conv_score': 'MIN(转化率/5.0%,1)×100',
            'cost_score': 'MAX(0,MIN((20-成本)/20,1))×100',
            't1': '得分≥78 且 转化≥3.5% 且 成本≤¥6.0 且 规模≥12,000 且 DG-03完备',
            't2': '不满足T1但 得分≥62 且 规模≥8,000',
            'touch': '可触达=规模×覆盖率；预期新客=可触达×转化率取整；成本=可触达×成本；CAC=成本÷新客',
        },
        'segments': segs_out,
        'plan': {
            'included': [s['code'] for s in funded],
            't2_priority_order': [s['code'] for s in t2_order],
            'budget': BUDGET,
            'target_new': TARGET_NEW,
            'plan_cost': plan_cost,
            'plan_new': plan_new,
            'plan_cac': plan_cac,
            'budget_remaining': round(BUDGET - plan_cost, 2),
        },
        'equations': {
            'tier_counts': 'T1主攻4（G01/G02/G05/G10冻结）+T2培育5（G03/G04/G06/G07/G09）+T3观察1（G08）+排除2（G11/G12）=12',
            'plan_total': f'{plan_cost}={sum(s["cost_sum"] for s in funded)}；{plan_new}={sum(s["newc"] for s in funded)}；CAC={plan_cost}/{plan_new}={plan_cac}',
            'budget': f'{plan_cost}≤{BUDGET}；结余{round(BUDGET - plan_cost, 2)}',
            'new_customers': f'{plan_new}≥{TARGET_NEW}',
        },
        'boundary_cases': [
            'G04得分82.5四项T1条件全过但行为特征缺失→DG-03降级T2',
            'G10得分79.0达T1线但DMP竞品合规冻结→分层T1执行排除',
            'G05规模15,000压线≥12,000→T1',
            'G09得分76.1<78且规模9,500<12,000、成本6.8>6.0→T2',
            'G08得分61.0<62→T3（契合度45价格带错配）',
            'G11月龄段×孕产周期不自洽→排除不评分',
            'G12非新客老客换购→排除不评分',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    t1 = [s for s in SEGS if s['tier'] == 'T1主攻']
    t2 = [s for s in SEGS if s['tier'] == 'T2培育']
    t3 = [s for s in SEGS if s['tier'] == 'T3观察']
    exc = [s for s in SEGS if s['tier'] == '排除']
    assert [s['code'] for s in t1] == ['G01', 'G02', 'G05', 'G10'], t1
    assert sorted(s['code'] for s in t2) == ['G03', 'G04', 'G06', 'G07', 'G09'], t2
    assert [s['code'] for s in t3] == ['G08'], t3
    assert sorted(s['code'] for s in exc) == ['G11', 'G12'], exc
    assert SEGS[9].get('frozen', False) is True  # G10
    funded = [s for s in SEGS if s['tier'] in ('T1主攻', 'T2培育') and not s.get('frozen', False)]
    assert len(funded) == 8
    assert sum(s['newc'] for s in funded) == 1816
    assert round(sum(s['cost_sum'] for s in funded), 2) == 196890.0
    g01 = SEGS[0]
    assert g01['score'] == 81.1 and g01['cac'] == 155.93
    g04 = SEGS[3]
    assert g04['score'] == 82.5 and g04['tier'] == 'T2培育'
    g08 = SEGS[7]
    assert g08['score'] == 61.0 and g08['tier'] == 'T3观察'
    print('validate OK: T1=4(1冻结) T2=5 T3=1 排除=2 计划新客1816 成本196890')


def main():
    evaluate()
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()


if __name__ == '__main__':
    main()
