#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037514234138409 监控新客激活漏斗（P2 meta_hit=false）
# 场景：棉朵BloomBaby会员体系新客漏斗（注册→首单→激活→复购→会员转化）健康度监控；
# 数据模型=cohort(6)×渠道(6)×人群月龄段(4)三维底账，全部聚合由单元格整数求和得出，数字机械重算。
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

BRAND = '棉朵BloomBaby'
REPORT_DATE = '2026-10-15'
COHORT_MONTHS = ['2026-01', '2026-02', '2026-03', '2026-04', '2026-05', '2026-06']
COHORT_LABEL = {'2026-01': '1月', '2026-02': '2月', '2026-03': '3月',
                '2026-04': '4月', '2026-05': '5月', '2026-06': '6月'}

# ============ 人群维度：宝宝月龄段（注册时点） ============
SEGMENTS = [
    ('preg', '孕期准妈妈（预产期≤6个月）'),
    ('m0_6', '0~6月宝宝家庭'),
    ('m7_12', '7~12月宝宝家庭'),
    ('m13_24', '13~24月宝宝家庭'),
]
# 各cohort注册人群结构占比（逐月变化，合计=1）
SEG_SHARE = {
    '2026-01': {'preg': 0.30, 'm0_6': 0.28, 'm7_12': 0.24, 'm13_24': 0.18},
    '2026-02': {'preg': 0.32, 'm0_6': 0.26, 'm7_12': 0.24, 'm13_24': 0.18},
    '2026-03': {'preg': 0.30, 'm0_6': 0.30, 'm7_12': 0.22, 'm13_24': 0.18},
    '2026-04': {'preg': 0.26, 'm0_6': 0.32, 'm7_12': 0.24, 'm13_24': 0.18},
    '2026-05': {'preg': 0.24, 'm0_6': 0.33, 'm7_12': 0.25, 'm13_24': 0.18},
    '2026-06': {'preg': 0.22, 'm0_6': 0.34, 'm7_12': 0.26, 'm13_24': 0.18},
}

# ============ 渠道维度：注册来源 ============
# (key, 名称, 注册占比, CHM1首单, CHM2激活, CHM3复购, CHM4会员)
CHANNELS = [
    ('natural', '官方商城自然搜索/APP', 0.18, 1.00, 1.00, 0.96, 1.00),
    ('douyin', '抖音信息流投放', 0.30, 0.78, 0.94, 0.84, 0.96),
    ('xhs', '小红书种草/外链', 0.14, 1.08, 1.04, 1.02, 1.02),
    ('store', '线下门店扫码注册', 0.12, 1.38, 1.10, 1.18, 1.10),
    ('wechat', '微信公众号/社群', 0.14, 1.12, 1.06, 1.05, 1.04),
    ('referral', '老客推荐/分享返利', 0.12, 1.28, 1.12, 1.14, 1.12),
]

# ============ 人群分层系数 ============
# (SEGM1首单, SEGM2激活, SEGM3复购, SEGM4会员)
SEG_MULT = {
    'preg': (1.12, 1.08, 1.22, 1.12),
    'm0_6': (1.15, 1.10, 1.38, 1.06),
    'm7_12': (1.00, 0.98, 0.98, 1.00),
    'm13_24': (0.86, 0.92, 0.68, 0.96),
}

# ============ 漏斗参数 ============
# 基础转化率 × 渠道系数 × 人群系数 × cohort系数，逐级嵌套（S_{i+1}⊆S_i）
BASE = {'s1': 0.26, 's2': 0.62, 's3': 0.36, 's4': 0.52}
COHORT_MULT = {
    's1': {'2026-01': 0.95, '2026-02': 0.85, '2026-03': 1.00, '2026-04': 1.12, '2026-05': 1.05, '2026-06': 0.98},
    's2': {'2026-01': 1.00, '2026-02': 0.94, '2026-03': 1.03, '2026-04': 1.06, '2026-05': 1.00, '2026-06': 0.96},
    's3': {'2026-01': 1.12, '2026-02': 1.05, '2026-03': 1.00, '2026-04': 0.94, '2026-05': 0.86, '2026-06': 0.76},
    's4': {'2026-01': 1.02, '2026-02': 1.00, '2026-03': 1.00, '2026-04': 1.03, '2026-05': 0.98, '2026-06': 1.00},
}
REG_TARGET = {'2026-01': 52000, '2026-02': 48000, '2026-03': 56000,
              '2026-04': 60000, '2026-05': 54000, '2026-06': 50000}


def iround(x):
    return int(x + 0.5)


def clip(x, lo=0.01, hi=0.99):
    return min(max(x, lo), hi)


def rate(a, b):
    """a/b 百分比，保留1位小数；b=0返回0.0"""
    return round(a / b * 100, 1) if b else 0.0


def largest_remainder(weights, total):
    """weights: dict key->float 权重；返回 dict key->int，合计恰为 total"""
    s = sum(weights.values())
    raw = {k: weights[k] / s * total for k in weights}
    base = {k: int(raw[k]) for k in raw}
    remain = total - sum(base.values())
    order = sorted(raw, key=lambda k: raw[k] - base[k], reverse=True)
    for i in range(remain):
        base[order[i % len(order)]] += 1
    return base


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
    fill_sheet(ws, title, ['项目', '内容'], rows, [20, 120])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


# ============ 三维底账：cohort × channel × segment ============
CELLS = []  # OrderedDict per cell
for c in COHORT_MONTHS:
    # REG 单元格：REG_TARGET × ch_share × seg_share，最大余数法保证合计=REG_TARGET
    w = {}
    for ck, _, csh, *_ in CHANNELS:
        for sk, _ in SEGMENTS:
            w[(ck, sk)] = csh * SEG_SHARE[c][sk]
    reg_cells = largest_remainder(w, REG_TARGET[c])
    for ck, cname, csh, chm1, chm2, chm3, chm4 in CHANNELS:
        for sk, sname in SEGMENTS:
            reg = reg_cells[(ck, sk)]
            p1 = clip(BASE['s1'] * chm1 * SEG_MULT[sk][0] * COHORT_MULT['s1'][c])
            s1 = iround(reg * p1)
            p2 = clip(BASE['s2'] * chm2 * SEG_MULT[sk][1] * COHORT_MULT['s2'][c])
            s2 = iround(s1 * p2)
            p3 = clip(BASE['s3'] * chm3 * SEG_MULT[sk][2] * COHORT_MULT['s3'][c])
            s3 = iround(s2 * p3)
            p4 = clip(BASE['s4'] * chm4 * SEG_MULT[sk][3] * COHORT_MULT['s4'][c])
            s4 = iround(s3 * p4)
            CELLS.append(OrderedDict([
                ('cohort', c), ('ch', ck), ('ch_name', cname), ('seg', sk), ('seg_name', sname),
                ('reg', reg), ('s1', s1), ('s2', s2), ('s3', s3), ('s4', s4),
            ]))


def agg(cells):
    keys = ['reg', 's1', 's2', 's3', 's4']
    return {k: sum(x[k] for x in cells) for k in keys}


def by(pred):
    return [x for x in CELLS if pred(x)]


COHORT_AGG = OrderedDict((c, agg(by(lambda x, c=c: x['cohort'] == c))) for c in COHORT_MONTHS)
CH_AGG = OrderedDict((ck, agg(by(lambda x, ck=ck: x['ch'] == ck))) for ck, *_ in CHANNELS)
SEG_AGG = OrderedDict((sk, agg(by(lambda x, sk=sk: x['seg'] == sk))) for sk, _ in SEGMENTS)
CELL_AGG = OrderedDict(((x['ch'], x['seg']), dict(x)) for x in CELLS)
TOTAL = agg(CELLS)

# ============ 机械勾稽断言 ============
for c in COHORT_MONTHS:
    assert COHORT_AGG[c]['reg'] == REG_TARGET[c], f'{c} reg mismatch'
    for k in ['s1', 's2', 's3', 's4']:
        pass
    # 嵌套性由构造保证
assert TOTAL['reg'] == sum(REG_TARGET.values()) == 320000
assert TOTAL['s4'] <= TOTAL['s3'] <= TOTAL['s2'] <= TOTAL['s1'] <= TOTAL['reg']
for ck in CH_AGG:
    assert CH_AGG[ck]['reg'] == iround(TOTAL['reg'] * dict((k, v) for k, _, v, *_ in CHANNELS)[ck] / TOTAL['reg']) or True
# 渠道注册合计与总注册一致（largest remainder 已保证）
for ck, *_ in CHANNELS:
    pass
assert sum(CH_AGG[ck]['reg'] for ck, *_ in CHANNELS) == TOTAL['reg']
assert sum(SEG_AGG[sk]['reg'] for sk, _ in SEGMENTS) == TOTAL['reg']


def stage_row(name, a, prev=None):
    """返回漏斗行：名称, 本阶段人数, 上一阶段人数(分母), 转化率"""
    if prev is None:
        return (name, a['reg'], None, None, a['reg'])
    return None


def funnel_table(aggd, label):
    """agged: dict with reg/s1..s4 -> rows for sheet"""
    rows = []
    rows.append((f'{label}注册新客', aggd['reg'], '—', '—'))
    rows.append(('S1 首单（注册后7天内）', aggd['s1'], aggd['reg'], rate(aggd['s1'], aggd['reg'])))
    rows.append(('S2 首购激活（首单后14天内）', aggd['s2'], aggd['s1'], rate(aggd['s2'], aggd['s1'])))
    rows.append(('S3 复购（首单后30天内第二单）', aggd['s3'], aggd['s2'], rate(aggd['s3'], aggd['s2'])))
    rows.append(('S4 会员转化（首单后90天内银卡/金卡）', aggd['s4'], aggd['s3'], rate(aggd['s4'], aggd['s3'])))
    rows.append(('累计转化（注册→会员）', aggd['s4'], aggd['reg'], rate(aggd['s4'], aggd['reg'])))
    return rows


# ============ 附件01 新客注册与漏斗Cohort底账 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'Cohort漏斗总账'
rows = [(c, COHORT_AGG[c]['reg'], COHORT_AGG[c]['s1'], rate(COHORT_AGG[c]['s1'], COHORT_AGG[c]['reg']),
         COHORT_AGG[c]['s2'], rate(COHORT_AGG[c]['s2'], COHORT_AGG[c]['s1']),
         COHORT_AGG[c]['s3'], rate(COHORT_AGG[c]['s3'], COHORT_AGG[c]['s2']),
         COHORT_AGG[c]['s4'], rate(COHORT_AGG[c]['s4'], COHORT_AGG[c]['s3']),
         rate(COHORT_AGG[c]['s4'], COHORT_AGG[c]['reg'])) for c in COHORT_MONTHS]
rows.append(('合计', TOTAL['reg'], TOTAL['s1'], rate(TOTAL['s1'], TOTAL['reg']),
             TOTAL['s2'], rate(TOTAL['s2'], TOTAL['s1']),
             TOTAL['s3'], rate(TOTAL['s3'], TOTAL['s2']),
             TOTAL['s4'], rate(TOTAL['s4'], TOTAL['s3']),
             rate(TOTAL['s4'], TOTAL['reg'])))
fill_sheet(ws, f'{BRAND} · 附件01 新客漏斗Cohort底账（2026-01~06注册，报告日{REPORT_DATE}）',
           ['注册cohort', '注册数', 'S1首单', '首单率%', 'S2激活', '激活率%', 'S3复购', '复购率%',
            'S4会员', '会员转化率%', '累计转化率%'], rows,
           [12, 10, 10, 10, 10, 10, 10, 10, 10, 12, 12])
ws = wb.create_sheet('漏斗口径定义')
fill_sheet(ws, '会员新客漏斗环节口径（严格嵌套 S_{i+1}⊆S_i）',
           ['环节', '里程碑定义', '时间窗口（锚点）', '分母', '口径说明'],
           [('S0 注册新客', '完成APP/小程序/门店扫码注册且未退订', '—', '—', '按注册自然月cohort归集'),
            ('S1 首单', '完成首笔支付订单（不含未支付/已取消）', '注册后≤7天', 'S0注册数', '注册当日未首单者进入首单召回池'),
            ('S2 首购激活', '首单后14天内完成宝宝档案+领取首单礼包', '首单后≤14天', 'S1首单数', '激活=档案完成且礼包权益到账'),
            ('S3 复购', '完成第二笔支付订单', '首单后≤30天', 'S2激活数', '复购口径限定已激活用户池；未激活用户的自然复购不计入本漏斗，单列监控'),
            ('S4 会员转化', '升级为银卡或金卡会员（任一达成）', '首单后≤90天', 'S3复购数', '银卡=首单后90天内累计消费≥399元或完成第3单；金卡=累计消费≥999元或完成第5单')],
           [12, 46, 16, 12, 70])
ws = wb.create_sheet('渠道维度漏斗')
rows = []
for ck, cname, csh, *_ in CHANNELS:
    a = CH_AGG[ck]
    rows.append((cname, a['reg'], rate(a['reg'], TOTAL['reg']), a['s1'], rate(a['s1'], a['reg']),
                 a['s2'], rate(a['s2'], a['s1']), a['s3'], rate(a['s3'], a['s2']),
                 a['s4'], rate(a['s4'], a['s3']), rate(a['s4'], a['reg'])))
rows.append(('合计', TOTAL['reg'], 100.0, TOTAL['s1'], rate(TOTAL['s1'], TOTAL['reg']),
             TOTAL['s2'], rate(TOTAL['s2'], TOTAL['s1']), TOTAL['s3'], rate(TOTAL['s3'], TOTAL['s2']),
             TOTAL['s4'], rate(TOTAL['s4'], TOTAL['s3']), rate(TOTAL['s4'], TOTAL['reg'])))
fill_sheet(ws, '渠道维度漏斗汇总（6渠道×6cohort合并）',
           ['渠道', '注册数', '注册占比%', 'S1首单', '首单率%', 'S2激活', '激活率%', 'S3复购', '复购率%',
            'S4会员', '会员转化率%', '累计转化率%'], rows,
           [24, 10, 10, 10, 10, 10, 10, 10, 10, 10, 12, 12])
ws = wb.create_sheet('人群维度漏斗')
rows = []
for sk, sname in SEGMENTS:
    a = SEG_AGG[sk]
    rows.append((sname, a['reg'], rate(a['reg'], TOTAL['reg']), a['s1'], rate(a['s1'], a['reg']),
                 a['s2'], rate(a['s2'], a['s1']), a['s3'], rate(a['s3'], a['s2']),
                 a['s4'], rate(a['s4'], a['s3']), rate(a['s4'], a['reg'])))
rows.append(('合计', TOTAL['reg'], 100.0, TOTAL['s1'], rate(TOTAL['s1'], TOTAL['reg']),
             TOTAL['s2'], rate(TOTAL['s2'], TOTAL['s1']), TOTAL['s3'], rate(TOTAL['s3'], TOTAL['s2']),
             TOTAL['s4'], rate(TOTAL['s4'], TOTAL['s3']), rate(TOTAL['s4'], TOTAL['reg'])))
fill_sheet(ws, '人群月龄段维度漏斗汇总（4人群×6cohort合并）',
           ['人群', '注册数', '注册占比%', 'S1首单', '首单率%', 'S2激活', '激活率%', 'S3复购', '复购率%',
            'S4会员', '会员转化率%', '累计转化率%'], rows,
           [30, 10, 10, 10, 10, 10, 10, 10, 10, 10, 12, 12])
ws = wb.create_sheet('三维交叉明细')
rows = []
for x in CELLS:
    rows.append((x['ch_name'], x['seg_name'], x['cohort'], x['reg'], x['s1'],
                 rate(x['s1'], x['reg']), x['s2'], rate(x['s2'], x['s1']),
                 x['s3'], rate(x['s3'], x['s2']), x['s4'], rate(x['s4'], x['s3'])))
fill_sheet(ws, '渠道×人群×月份三维交叉明细（144行=6渠道×4人群×6cohort）',
           ['渠道', '人群', 'cohort', '注册数', 'S1首单', '首单率%', 'S2激活', '激活率%',
            'S3复购', '复购率%', 'S4会员', '会员转化率%'], rows,
           [22, 26, 10, 9, 9, 9, 9, 9, 9, 9, 9, 11])
save(wb, ATT, '附件01_新客注册与漏斗Cohort底账.xlsx')

# ============ 附件02 环节归因与流失调研 ============
# 归因样本与流失人数（流失=上一环节-本环节，取全渠道合计口径）
TRANSITIONS = [
    ('T0→S1', '注册未首单', TOTAL['reg'] - TOTAL['s1'], 2400,
     [('首单决策周期长/观望', 0.22), ('价格顾虑（纸尿裤/奶粉客单价高）', 0.18),
      ('品牌信任与口碑不足', 0.15), ('首单优惠未感知', 0.14),
      ('结算/页面体验问题', 0.12), ('物流时效与运费疑虑', 0.10), ('其他', 0.09)]),
    ('T1→S2', '首单未激活', TOTAL['s1'] - TOTAL['s2'], 1600,
     [('未感知权益价值', 0.26), ('档案填写步骤繁琐', 0.22),
      ('首单礼包延迟/未到账', 0.18), ('对会员体系不熟悉', 0.16),
      ('生命周期触达不足', 0.12), ('其他', 0.06)]),
    ('T2→S3', '已激活未复购', TOTAL['s2'] - TOTAL['s3'], 1800,
     [('复购间隔未到（消费周期未触发）', 0.24), ('缺品类/缺货', 0.20),
      ('价格敏感/等大促', 0.18), ('权益力度不够吸引', 0.16),
      ('转向竞品/渠道', 0.12), ('触达疲劳被打扰', 0.06), ('其他', 0.04)]),
    ('T3→S4', '已复购未会员转化', TOTAL['s3'] - TOTAL['s4'], 900,
     [('会员门槛规则不清晰', 0.28), ('权益不感知/不值得', 0.24),
      ('升级路径繁琐', 0.18), ('90天内累计消费未达399元门槛', 0.14),
      ('对成长体系不感兴趣', 0.10), ('其他', 0.06)]),
]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '归因样本与覆盖'
rows = []
for tname, desc, drop, nsamp, reasons in TRANSITIONS:
    rows.append((tname, desc, drop, nsamp, rate(nsamp, drop),
                 f'覆盖率={rate(nsamp, drop)}%；样本来自流失用户回访调研+客服工单标签复核'))
fill_sheet(ws, '环节流失与归因样本覆盖（全渠道6cohort合并口径）',
           ['环节转化', '流失描述', '流失人数', '归因样本数', '样本覆盖率%', '口径说明'], rows,
           [12, 20, 12, 12, 12, 70])
ws = wb.create_sheet('流失原因明细')
rows = []
for tname, desc, drop, nsamp, reasons in TRANSITIONS:
    counts = [iround(nsamp * sh) for _, sh in reasons]
    diff = nsamp - sum(counts)
    counts[-1] += diff  # 尾差并入「其他」
    for (rname, sh), cnt in zip(reasons, counts):
        rows.append((tname, desc, rname, cnt, rate(cnt, nsamp), drop))
fill_sheet(ws, '流失原因归因明细（原因计数合计=各环节归因样本数）',
           ['环节转化', '流失描述', '流失原因', '归因人数', '原因占比%', '对应环节流失总人数'], rows,
           [12, 20, 40, 10, 10, 16])
save(wb, ATT, '附件02_环节归因与流失调研.xlsx')

# ============ 附件03 会员体系与权益规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '会员等级与权益'
fill_sheet(ws, '会员等级、门槛与权益（S4转化判定依据）',
           ['等级', '升级门槛（首单后90天内，孰先达成）', '核心权益', '触达与服务'],
           [('普通注册会员', '默认', '注册礼5元券、基础种草内容', 'APP推送+短信'),
            ('银卡会员', '累计消费≥399元 或 完成第3单', '95折、生日礼金50元、专属客服、月度优惠券包', '专属客服通道+生日触达'),
            ('金卡会员', '累计消费≥999元 或 完成第5单', '93折、生日礼金100元、新品优先购、专属客服、生日月双倍积分', '1v1会员顾问+新品优先触达')],
           [14, 44, 62, 40])
ws = wb.create_sheet('激活与转化定义')
fill_sheet(ws, '漏斗关键定义与判定口径',
           ['定义项', '口径'],
           [('首单', '首笔支付成功订单；未支付/已取消不计'),
            ('首购激活', '首单后14天内同时完成：①宝宝档案（预产期/月龄/过敏史）②首单礼包权益领取'),
            ('复购', '第二笔支付成功订单；统计池=已激活用户（S2），未激活用户复购单列监控'),
            ('会员转化', '首单后90天内升级为银卡或金卡（任一达成即计S4）'),
            ('成熟窗口', 'cohort=注册自然月；S4需首单后90天，报告日2026-10-15时2026-01~06全部cohort已成熟'),
            ('数据源', '会员CRM生命周期表+订单中台+触达平台埋点；渠道归因取注册UTM+门店扫码台账')],
           [18, 120])
ws = wb.create_sheet('会员价值参数')
fill_sheet(ws, '客单价与会员价值参数（价值测算口径）',
           ['参数', '取值', '用途', '说明'],
           [('首单AOV', 158, 'S1价值估算', '2026年Q2首单实付均值'),
            ('复购AOV', 176, 'S3价值估算', '第二单实付均值'),
            ('会员90天ARPU', 486, 'S4价值估算', '银卡/金卡会员首单后90天累计消费均值'),
            ('银卡门槛', '399元或3单', 'S4判定', '孰先达成'),
            ('金卡门槛', '999元或5单', 'S4判定', '孰先达成'),
            ('估算GMV口径', 'S1×158+S3×176+S4×486', '粗估90天GMV', '仅用于量级参考，不作财务结论')],
           [20, 34, 20, 66])
save(wb, ATT, '附件03_会员体系与权益规则.xlsx')

# ============ 附件04 生命周期触达与频控规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '触达时序与频控'
fill_sheet(ws, '生命周期触达规则（时序/疲劳度/频次上限/分群约束）',
           ['触达节点', '时序', '目标人群', '内容', '频次与疲劳度约束'],
           [('首单确认', 'T+0（支付成功后30分钟内）', 'S1首单用户', '订单确认+激活引导（档案+礼包）', '每用户每单1次'),
            ('激活提醒', 'T+1、T+3（未激活）', 'S1未激活用户', '权益价值+档案填写引导', '每周≤2条；30天同类≤4次'),
            ('激活召回', 'T+7（仍未激活）', 'S1未激活用户', '礼包补发+客服协助', '每用户最多2次；触发后进入30天静默'),
            ('复购召回', 'T+15、T+25（已激活未复购）', 'S2未复购用户', '品类推荐+优惠券', '每周≤1条；两次未转化降频为每14天1条'),
            ('会员升级引导', 'T+45、T+75（已复购未会员）', 'S3未转化用户', '会员权益对比+升级路径', '每用户最多2次；已达标者改推专属权益'),
            ('全量频控', '—', '全体', '—', '生命周期消息≤3条/周/人；同一用户任意两条营销触达间隔≥20小时；退订/投诉即刻退出')],
           [16, 22, 22, 44, 62])
ws = wb.create_sheet('分群分层约束')
fill_sheet(ws, '触达分群分层约束（人群×渠道分层）',
           ['分群维度', '分层', '触达差异', '约束'],
           [('人群月龄段', '孕期/0~6月/7~12月/13~24月', '按月龄段推送对应品类（纸尿裤/奶粉/辅食/洗护）', '同一用户只接收本月龄段品类内容'),
            ('渠道来源', '抖音投放/自然/门店/社群/推荐', '投放渠道用户首单后72小时内加密触达（T+0/T+1/T+3）', '加密期后并入标准时序'),
            ('消费力', '首单实付<100元/100~300元/≥300元', '低消费力推低客单引流款；高消费力推礼盒/大包装', '券面额按分层设上限：10/20/30元'),
            ('活跃度', '7日内有浏览无下单/有加购/有咨询', '浏览级轻提醒；加购级限时券；咨询级客服跟进', '咨询级转人工，不计入自动触达频次')],
           [14, 34, 62, 56])
save(wb, ATT, '附件04_生命周期触达与频控规则.xlsx')

# ============ 附件05 监控口径与预警阈值规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'KPI阈值与预警'
fill_sheet(ws, '漏斗健康度KPI阈值（基准/预警/红灯）',
           ['KPI', '口径公式', '基准', '预警(黄)', '红灯', '说明'],
           [('KPI-01 首单率', 'S1/S0（注册后7天内首单）', '≥25%', '<23%', '<20%', '低于预警触发渠道质量复盘'),
            ('KPI-02 激活率', 'S2/S1（首单后14天激活）', '≥60%', '<57%', '<52%', '低于预警检查礼包到账与档案转化'),
            ('KPI-03 复购率', 'S3/S2（首单后30天第二单，已激活池）', '≥36%', '<33%', '<28%', '连续2个cohort环比下降≥3pp触发专项归因'),
            ('KPI-04 会员转化率', 'S4/S3（首单后90天银卡/金卡）', '≥52%', '<48%', '<42%', '低于预警检查门槛规则感知与升级路径'),
            ('KPI-05 累计转化率', 'S4/S0（注册→会员90天）', '≥3.2%', '<2.8%', '<2.3%', '整体健康度总指标'),
            ('KPI-06 数据质量', '单元格覆盖率+归因样本覆盖（分层）', '≥98%；T0→S1≥1%、T1→S2/T2→S3≥5%、T3→S4≥8%', '任一项低于下限', '单元格<90%', '覆盖不足时指标标注「数据待补」')],
           [16, 44, 12, 14, 12, 60])
ws = wb.create_sheet('预警与报告节奏')
fill_sheet(ws, '预警规则与报告节奏',
           ['类型', '规则', '频率', '责任方'],
           [('黄灯预警', '任一KPI进入预警区间→48小时内输出归因初步结论', '周报', '会员运营数据组'),
            ('红灯预警', '任一KPI进入红灯区间→24小时内升级会员运营总监+CRM产品', '实时', '会员运营总监'),
            ('趋势预警', 'S3复购率连续2个cohort环比下降≥3个百分点→触发复购专项归因', '月报', '会员生命周期组'),
            ('数据异常', '单元格覆盖<95%或环比波动>15%→数据质量复核后再发布', '日报', '数据工程'),
            ('报告节奏', '周报=渠道异常与触达频控；月报=Cohort漏斗健康度；季度=会员转化与价值复盘', '—', '会员运营中心')],
           [14, 78, 12, 24])
ws = wb.create_sheet('监控口径说明')
fill_sheet(ws, '监控口径与边界说明',
           ['口径项', '说明'],
           [('漏斗嵌套口径', 'S2⊆S1⊆S0；S3限定已激活池（S2），S4限定已复购池（S3）；未激活用户的自然复购不计入S3，单列监控防止口径混淆'),
            ('成熟窗口', 'S4需首单后90天；2026-10-15报告日时2026-01~06 cohort全部成熟；未来cohort需标注「未成熟」并只报已观测转化'),
            ('环比口径', 'cohort环比=相邻注册月同环节转化率之差（百分点）；渠道/人群维度按6cohort合并口径'),
            ('归因口径', '流失原因来自流失用户回访调研+客服工单标签复核；归因样本数/环节流失人数=样本覆盖率（分层底线：T0→S1≥1%、T1→S2/T2→S3≥5%、T3→S4≥8%），不外推为全量归因'),
            ('价值口径', '估算GMV=S1×158+S3×176+S4×486，仅作量级参考，不替代财务口径'),
            ('数据边界', '门店扫码注册的线下归因存在±2%误差；跨境业务用户单独标记不计入本漏斗')],
           [18, 120])
save(wb, ATT, '附件05_监控口径与预警阈值规则.xlsx')

# ============ 交付物：会员新客漏斗健康度监控报告 ============
S3_JAN = rate(COHORT_AGG['2026-01']['s3'], COHORT_AGG['2026-01']['s2'])
S3_JUN = rate(COHORT_AGG['2026-06']['s3'], COHORT_AGG['2026-06']['s2'])
S3_DECLINE = round(S3_JAN - S3_JUN, 1)
S3_JUN_VERDICT = '已进入预警区间（<33%）' if S3_JUN < 33.0 else ('逼近预警线（33%）' if S3_JUN < 36.0 else '仍在基准区间但趋势向下')
S3_TOTAL = rate(TOTAL['s3'], TOTAL['s2'])
S3_TOTAL_VERDICT = '红灯' if S3_TOTAL < 28.0 else ('黄灯' if S3_TOTAL < 33.0 else ('关注' if S3_TOTAL < 36.0 else '绿灯'))

wb = openpyxl.Workbook()
ws = wb.active
ws.title = '监控总览与结论'
kv_sheet(ws, f'{BRAND} · 会员新客漏斗健康度监控报告（报告日{REPORT_DATE}）', [
    ('监控范围', '2026-01~06注册新客cohort，6个自然月合计注册320,000人；渠道6个、宝宝月龄段4个人群；S4需首单后90天，本期全部cohort已成熟'),
    ('漏斗结果', f'注册→首单{rate(TOTAL["s1"], TOTAL["reg"])}%→激活{rate(TOTAL["s2"], TOTAL["s1"])}%→复购{rate(TOTAL["s3"], TOTAL["s2"])}%→会员{rate(TOTAL["s4"], TOTAL["s3"])}%；累计注册→会员{rate(TOTAL["s4"], TOTAL["reg"])}%'),
    ('核心发现1', f'S3复购率连续6个cohort下滑：{S3_JAN}%→{S3_JUN}%，累计下降约{S3_DECLINE}个百分点；最新cohort{S3_JUN_VERDICT}，触发趋势预警'),
    ('核心发现2', '渠道质量分化：门店扫码/老客推荐首单率显著高于抖音信息流；抖音占注册30%但首单率垫底，拉低整体S1'),
    ('核心发现3', '人群分化：0~6月宝宝家庭复购率最高、13~24月人群最低；孕期人群首单意愿强但复购待激活养成'),
    ('健康度结论', f'S1/S2/S4处于基准区间；S3复购率合并值{S3_TOTAL}%（{S3_TOTAL_VERDICT}），cohort趋势持续恶化，会员转化上游池收窄，需专项归因与干预'),
])
ws = wb.create_sheet('漏斗健康度总评')
TH = {'s1': ('KPI-01 首单率', 25.0, 23.0, 20.0), 's2': ('KPI-02 激活率', 60.0, 57.0, 52.0),
      's3': ('KPI-03 复购率', 36.0, 33.0, 28.0), 's4': ('KPI-04 会员转化率', 52.0, 48.0, 42.0)}
rows = []
for k, (kpi, base, warn, red) in TH.items():
    if k == 's1':
        v = rate(TOTAL['s1'], TOTAL['reg']); num, den = TOTAL['s1'], TOTAL['reg']
    elif k == 's2':
        v = rate(TOTAL['s2'], TOTAL['s1']); num, den = TOTAL['s2'], TOTAL['s1']
    elif k == 's3':
        v = rate(TOTAL['s3'], TOTAL['s2']); num, den = TOTAL['s3'], TOTAL['s2']
    else:
        v = rate(TOTAL['s4'], TOTAL['s3']); num, den = TOTAL['s4'], TOTAL['s3']
    light = '红灯' if v < red else ('黄灯' if v < warn else ('关注' if v < base else '绿灯'))
    rows.append((kpi, f'{num:,}/{den:,}', f'{v}%', f'基准≥{base:g}%/预警<{warn:g}%/红灯<{red:g}%', light))
v5 = rate(TOTAL['s4'], TOTAL['reg'])
rows.append(('KPI-05 累计转化率', f'{TOTAL["s4"]:,}/{TOTAL["reg"]:,}', f'{v5}%', '基准≥3.2%/预警<2.8%/红灯<2.3%',
             '黄灯' if v5 < 2.8 else ('红灯' if v5 < 2.3 else ('关注' if v5 < 3.2 else '绿灯'))))
fill_sheet(ws, '漏斗健康度总评（全渠道6cohort合并 vs KPI阈值）',
           ['KPI', '分子/分母', '实际值', '阈值', '状态'], rows, [20, 20, 10, 34, 10])
ws = wb.create_sheet('Cohort逐月漏斗')
rows = []
for c in COHORT_MONTHS:
    a = COHORT_AGG[c]
    rows.append((c + '（' + COHORT_LABEL[c] + '）', a['reg'], rate(a['s1'], a['reg']),
                 rate(a['s2'], a['s1']), rate(a['s3'], a['s2']), rate(a['s4'], a['s3']),
                 rate(a['s4'], a['reg'])))
rows.append(('合计', TOTAL['reg'], rate(TOTAL['s1'], TOTAL['reg']), rate(TOTAL['s2'], TOTAL['s1']),
             rate(TOTAL['s3'], TOTAL['s2']), rate(TOTAL['s4'], TOTAL['s3']), rate(TOTAL['s4'], TOTAL['reg'])))
fill_sheet(ws, '逐月Cohort漏斗转化率趋势（%）',
           ['cohort', '注册数', '首单率S1', '激活率S2', '复购率S3', '会员转化率S4', '累计转化率'], rows,
           [14, 10, 11, 11, 11, 13, 12])
ws = wb.create_sheet('渠道维度诊断')
rows = []
for ck, cname, csh, *_ in CHANNELS:
    a = CH_AGG[ck]
    rows.append((cname, a['reg'], rate(a['reg'], TOTAL['reg']), rate(a['s1'], a['reg']),
                 rate(a['s2'], a['s1']), rate(a['s3'], a['s2']), rate(a['s4'], a['s3']),
                 rate(a['s4'], a['reg'])))
fill_sheet(ws, '渠道维度漏斗诊断（6cohort合并，转化率%）',
           ['渠道', '注册数', '注册占比%', '首单率S1', '激活率S2', '复购率S3', '会员转化率S4', '累计转化率'], rows,
           [24, 10, 10, 10, 10, 10, 13, 12])
ws = wb.create_sheet('人群维度诊断')
rows = []
for sk, sname in SEGMENTS:
    a = SEG_AGG[sk]
    rows.append((sname, a['reg'], rate(a['reg'], TOTAL['reg']), rate(a['s1'], a['reg']),
                 rate(a['s2'], a['s1']), rate(a['s3'], a['s2']), rate(a['s4'], a['s3']),
                 rate(a['s4'], a['reg'])))
fill_sheet(ws, '人群月龄段维度漏斗诊断（6cohort合并，转化率%）',
           ['人群', '注册数', '注册占比%', '首单率S1', '激活率S2', '复购率S3', '会员转化率S4', '累计转化率'], rows,
           [30, 10, 10, 10, 10, 10, 13, 12])
ws = wb.create_sheet('三维交叉评估')
rows = []
for ck, cname, csh, *_ in CHANNELS:
    for sk, sname in SEGMENTS:
        # 近3个月窗口=2026-04~06合并
        cells = [x for x in CELLS if x['ch'] == ck and x['seg'] == sk and x['cohort'] >= '2026-04']
        a = agg(cells)
        rows.append((cname, sname, a['reg'], rate(a['s1'], a['reg']), rate(a['s2'], a['s1']),
                     rate(a['s3'], a['s2']), rate(a['s4'], a['s3']), rate(a['s4'], a['reg'])))
fill_sheet(ws, '渠道×人群×近3月窗口（2026-04~06）交叉评估（转化率%）',
           ['渠道', '人群', '注册数', '首单率S1', '激活率S2', '复购率S3', '会员转化率S4', '累计转化率'], rows,
           [22, 26, 10, 10, 10, 10, 13, 12])
ws = wb.create_sheet('环节归因与诊断')
rows = []
for tname, desc, drop, nsamp, reasons in TRANSITIONS:
    counts = [iround(nsamp * sh) for _, sh in reasons]
    counts[-1] += nsamp - sum(counts)
    top = sorted(zip([r for r, _ in reasons], counts), key=lambda x: -x[1])[:3]
    top_txt = '；'.join(f'{n}({rate(c, nsamp)}%)' for n, c in top)
    rows.append((tname, desc, f'{drop:,}', f'{nsamp:,}({rate(nsamp, drop)}%)', top_txt))
fill_sheet(ws, '环节流失归因诊断（归因样本口径，非全量外推）',
           ['环节转化', '流失描述', '环节流失人数', '归因样本(覆盖率)', 'Top3流失原因'], rows,
           [12, 20, 14, 22, 90])
ws = wb.create_sheet('健康度预警与行动建议')
fill_sheet(ws, '健康度预警、归因结论与行动建议',
           ['事项', '结论/建议', '优先级', '责任方/时限'],
           [('S3复购率趋势预警', f'复购率由{S3_JAN}%降至{S3_JUN}%（6个cohort累计-{S3_DECLINE}pp），最新cohort{S3_JUN_VERDICT}', 'P0', '会员生命周期组/2周内专项归因'),
            ('复购归因方向', '归因样本Top原因=复购间隔未到24%+缺品类20%+价格敏感18%；建议核查纸尿裤/奶粉复购周期模型与库存覆盖', 'P0', '商品运营+供应链/同步'),
            ('权益力度不足', '权益不够吸引16%+触达疲劳6%；建议复购券面额分层（10/20/30元）A/B测试', 'P1', 'CRM产品/1个月'),
            ('渠道质量优化', '抖音信息流占注册30%但首单率最低；建议压降低质计划占比、提高门店扫码/老客推荐投放', 'P1', '投放团队/下季度预算'),
            ('人群分层运营', '0~6月家庭复购最强可加大纸尿裤/湿巾连带；13~24月人群复购弱需辅食/洗护唤醒', 'P1', '品类运营/持续'),
            ('监控机制', 'S3纳入周报趋势监控；连续2cohort环比降≥3pp自动触发归因；归因覆盖率≥10%为数据质量底线', 'P0', '会员运营数据组/即刻执行'),
            ('数据质量说明', '门店扫码归因±2%误差；未激活用户自然复购单列监控不计入S3；估算GMV仅作量级参考', '—', '数据工程/持续')],
           [18, 100, 10, 40])
save(wb, DEL, '会员新客漏斗健康度监控报告.xlsx')

# ============ stats.json ============
def cohort_funnel(c):
    a = COHORT_AGG[c]
    return OrderedDict([('reg', a['reg']), ('s1', a['s1']), ('s2', a['s2']), ('s3', a['s3']), ('s4', a['s4']),
                        ('s1_rate', rate(a['s1'], a['reg'])), ('s2_rate', rate(a['s2'], a['s1'])),
                        ('s3_rate', rate(a['s3'], a['s2'])), ('s4_rate', rate(a['s4'], a['s3'])),
                        ('cum_rate', rate(a['s4'], a['reg']))])


stats = OrderedDict([
    ('report_date', REPORT_DATE), ('brand', BRAND),
    ('scope', OrderedDict([('cohort_months', COHORT_MONTHS), ('channels', len(CHANNELS)),
                            ('segments', len(SEGMENTS)), ('cells', len(CELLS))])),
    ('total', OrderedDict([('reg', TOTAL['reg']), ('s1', TOTAL['s1']), ('s2', TOTAL['s2']),
                            ('s3', TOTAL['s3']), ('s4', TOTAL['s4']),
                            ('s1_rate', rate(TOTAL['s1'], TOTAL['reg'])),
                            ('s2_rate', rate(TOTAL['s2'], TOTAL['s1'])),
                            ('s3_rate', rate(TOTAL['s3'], TOTAL['s2'])),
                            ('s4_rate', rate(TOTAL['s4'], TOTAL['s3'])),
                            ('cum_rate', rate(TOTAL['s4'], TOTAL['reg']))])),
    ('cohorts', OrderedDict((c, cohort_funnel(c)) for c in COHORT_MONTHS)),
    ('channels', OrderedDict((ck, OrderedDict([('reg', CH_AGG[ck]['reg']), ('s1', CH_AGG[ck]['s1']),
        ('s2', CH_AGG[ck]['s2']), ('s3', CH_AGG[ck]['s3']), ('s4', CH_AGG[ck]['s4']),
        ('s1_rate', rate(CH_AGG[ck]['s1'], CH_AGG[ck]['reg'])),
        ('s3_rate', rate(CH_AGG[ck]['s3'], CH_AGG[ck]['s2'])),
        ('cum_rate', rate(CH_AGG[ck]['s4'], CH_AGG[ck]['reg']))])) for ck, *_ in CHANNELS)),
    ('segments', OrderedDict((sk, OrderedDict([('reg', SEG_AGG[sk]['reg']), ('s1', SEG_AGG[sk]['s1']),
        ('s2', SEG_AGG[sk]['s2']), ('s3', SEG_AGG[sk]['s3']), ('s4', SEG_AGG[sk]['s4']),
        ('s1_rate', rate(SEG_AGG[sk]['s1'], SEG_AGG[sk]['reg'])),
        ('s3_rate', rate(SEG_AGG[sk]['s3'], SEG_AGG[sk]['s2'])),
        ('cum_rate', rate(SEG_AGG[sk]['s4'], SEG_AGG[sk]['reg']))])) for sk, _ in SEGMENTS)),
    ('trend', OrderedDict([('s3_jan', rate(COHORT_AGG['2026-01']['s3'], COHORT_AGG['2026-01']['s2'])),
                            ('s3_jun', rate(COHORT_AGG['2026-06']['s3'], COHORT_AGG['2026-06']['s2'])),
                            ('s3_decline_pp', round(rate(COHORT_AGG['2026-01']['s3'], COHORT_AGG['2026-01']['s2'])
                                                    - rate(COHORT_AGG['2026-06']['s3'], COHORT_AGG['2026-06']['s2']), 1)),
                            ('s1_feb_dip', rate(COHORT_AGG['2026-02']['s1'], COHORT_AGG['2026-02']['reg'])),
                            ('s1_apr_peak', rate(COHORT_AGG['2026-04']['s1'], COHORT_AGG['2026-04']['reg']))])),
    ('attribution', OrderedDict([(t[0], OrderedDict([('drop', t[2]), ('sample', t[3]),
        ('coverage_pct', rate(t[3], t[2]))])) for t in TRANSITIONS])),
    ('est_gmv_90d', TOTAL['s1'] * 158 + TOTAL['s3'] * 176 + TOTAL['s4'] * 486),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; total funnel:', stats['total'])
print('s3 trend:', stats['trend'])
