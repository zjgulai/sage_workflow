#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037448730922795 评估会员体系贡献（P2 meta_hit=false）
# 场景：棉朵BloomBaby会员体系贡献评估——会员vs非会员复购/客单/频次/LTV同口径对比
#       +自选择偏差分层控制+增量归因（分层DiD+横截面差分×保守系数）+权益成本摘要。
# 全部关键数字由本脚本重算并断言：队列指标、分层增量、DiD增量、保守归因GMV、权益成本勾稽。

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

TID = '7709037448730922795'
REPORT_DATE = '2025-11-01'
W_START, W_END, W_DAYS = '2024-11-01', '2025-10-31', 365   # 评价窗口（含首尾）
B_START, B_END, B_DAYS = '2023-11-01', '2024-10-31', 366   # 基线窗口（分层+前后对照）

# ---------- 分层与时长规则（附件04权威口径） ----------
# 基线消费分层：按B期累计消费GMV（元）
STRATA = OrderedDict([
    ('L0', ('B期无消费记录（新客）', 0.0, 0.0)),        # gmv == 0
    ('S1', ('B期低消费 0<GMV<800', 0.0, 800.0)),
    ('S2', ('B期中消费 800≤GMV<3000', 800.0, 3000.0)),
    ('S3', ('B期高消费 GMV≥3000', 3000.0, float('inf'))),
])
# 会员时长（截至2025-10-31）：T1≤90天 / T2 91~365天 / T3>365天
TENURES = OrderedDict([
    ('T1', ('新会员 入会≤90天', 0, 90)),
    ('T2', ('成长会员 入会91~365天', 91, 365)),
    ('T3', ('老会员 入会>365天', 366, 99999)),
])
ATTRIB_FACTOR = 0.7      # 保守归因系数（残余自选择+活动混杂折减，附件04声明）
MARGIN_RATE = 0.30       # 增量毛利率口径（附件04声明）
DID_MIN_WINDOW = 91      # DiD队列= T2（会员窗口91~365天）

# ---------- 队列底表（附件01） ----------
# 每行: (组, 分层, 时长, W活跃买家n, W窗口天数w_days, W订单w_orders, W GMV w_gmv,
#        W复购买家w_repeat(≥2单), B订单b_orders, B GMV b_gmv, B复购买家b_repeat)
# 口径：n=评价窗口内有≥1笔消费的买家；会员指标只计会员生效窗口（入会日∩W）内订单；
#       B期指标为同一队列在B期的订单/GMV（T1/T2的B期全部为入会前，T3的B期已是会员期）。
CELLS = [
    # ---- 非会员组 NM（从未入会；w_days=b窗口均为365/366天） ----
    ('NM', 'L0', None,  8300, 365, 11620,  7450000, 1245,     0,        0,     0),
    ('NM', 'S1', None, 16240, 365, 22736,  9744000, 4872, 19540,  8120000,  5116),
    ('NM', 'S2', None, 11860, 365, 25606, 19684000, 7116, 21300, 16980000,  7116),
    ('NM', 'S3', None,  4860, 365, 14580, 21902000, 3888, 13920, 20640000,  3645),
    # ---- 会员 T3 老会员（入会>365天，会员窗口=W全程365天） ----
    ('MB', 'L0', 'T3',   180, 365,   360,   288000,   72,     0,        0,     0),
    ('MB', 'S1', 'T3',  3120, 365,  6240,  4680000, 1872,  5580,  2340000,  1560),
    ('MB', 'S2', 'T3',  6480, 365, 16200, 14040000, 4536, 13680, 11520000,  4104),
    ('MB', 'S3', 'T3',  5940, 365, 23760, 37622000, 5346, 20820, 31860000,  4752),
    # ---- 会员 T2 成长会员（入会91~365天，会员窗口=入会日至W止，天数见w_days） ----
    ('MB', 'L0', 'T2',  2940, 200,  4704,  3230000, 1176,     0,        0,     0),
    ('MB', 'S1', 'T2',  2860, 228,  4576,  2574000, 1144,  3720,  2200000,   930),
    ('MB', 'S2', 'T2',  5240, 240, 11016,  8830000, 3144,  9240,  7080000,  2620),
    ('MB', 'S3', 'T2',  3180, 250,  9540, 15660000, 2544,  8490, 12690000,  1908),
    # ---- 会员 T1 新会员（入会≤90天，会员窗口≤90天，仅描述不入归因） ----
    ('MB', 'L0', 'T1',  5860,  45,  8790,  4980000, 1758,     0,        0,     0),
    ('MB', 'S1', 'T1',  1240,  50,  1612,   806000,  310,  1550,   850000,   388),
    ('MB', 'S2', 'T1',  2180,  58,  3490,  2620000,  981,  3800,  2700000,  1086),
    ('MB', 'S3', 'T1',   980,  62,  2940,  4900000,  686,  2450,  3600000,   490),
]

# ---------- 权益清单与成本（附件03/05） ----------
REGISTERED_MEMBERS = 68500        # 注册会员总数（含沉睡）
ACTIVE_MEMBERS_W = None           # 由队列算：W活跃会员买家
SLEEPING_MEMBERS = None           # 注册-活跃
BENEFITS = [
    # (编号, 权益, 发放规则, 应发量, 实发量, 使用/核销量, 单位成本(元), 备注)
    ('B-01', '消费积分', '会员窗口GMV×5积分/元；1分=0.01元',
     '发放500,000,000分', '核销28,800,000分', '燃烧率5.76%', 0.01, '按核销分计成本'),
    ('B-02', '会员优惠券', '活跃会员月券+唤醒券+生日券',
     '应发412,000张', '实发398,600张', '核销69,755张(17.5%)', 12.8, '漏发13,400张已补发'),
    ('B-03', '运费险', '会员包裹自动投保', '应发118,400单', '实发115,900单', '全量计成本', 0.65, '漏发2,140/错发361单'),
    ('B-04', '生日礼', '生日当月会员赠礼盒', '应发8,640人', '实发8,520人', '全量计成本', 15.0, '漏发120补发/重发86追回'),
    ('B-05', '会员日折扣补贴', '会员日订单实付85折差额补贴', '会员日GMV 7,240,000元', '实付补贴231,680元', '按补贴额计', 1.0, '补贴率3.2%'),
]
BENEFIT_COSTS = {  # 元，脚本内显式列示便于勾稽
    'B-01': 288000.0,    # 28,800,000分×0.01
    'B-02': 892864.0,    # 69,755张×12.8
    'B-03': 75335.0,    # 115,900单×0.65
    'B-04': 127800.0,   # 8,520人×15
    'B-05': 231680.0,   # 7,240,000×3.2%
}

# ---------- 运营干预/活动（附件05，归因混杂披露） ----------
CAMPAIGNS = [
    ('ACT-01', '2025-04 会员日（4场）', '会员专属满减+积分翻倍', '会员活跃买家', '当月会员GMV 9,860,000元'),
    ('ACT-02', '2025-06 618大促会员券', '满200减30会员券', '全体会员', '核销31,200张/补贴96,400元'),
    ('ACT-03', '2025-08 新生儿季召回', '沉睡会员唤醒礼包', '沉睡≥90天会员', '触达46,000人/唤醒2,180人'),
    ('ACT-04', '2025-10 付费会员日', '年卡预售+专属折扣', '全体会员', '年卡预售4,120张'),
]
ISSUE_CASES = [
    ('CASE-01', 'B-02券批次', '2025-08会员月券漏发13,400张（名单与发放系统不同步）', '2025-08-15补发，核销率恢复至批次均值18.2%', '不追回，计入成本风险'),
    ('CASE-02', 'B-03运费险', '2025-05-12批次重复投保2,140单', '保险方确认为重复出单不重复赔付，实发按115,900单计', '成本按实发口径'),
    ('CASE-03', 'B-04生日礼', '2025-03系统时区导致86人重发生日礼', '追回成本1,290元，修复发放任务幂等', '追回1,290元'),
    ('CASE-04', 'B-01积分', '2025-07积分清零任务失败，7,420会员积分延迟清零', '补跑清零并公告，未造成超发', '无成本影响'),
]


def cell_metrics(c):
    """返回单元格派生指标 dict（W窗口与B窗口，年化口径）。"""
    _, _, _, n, wd, wo, wg, wr, bo, bg, br = c
    out = {'n': n}
    out['w_aov'] = wg / wo
    out['w_freq_ann'] = wo / n / wd * 365
    out['w_ltv_ann'] = wg / n / wd * 365
    out['w_rep'] = wr / n
    if bo > 0:
        out['b_aov'] = bg / bo
        out['b_freq_ann'] = bo / n / B_DAYS * 365
        out['b_ltv_ann'] = bg / n / B_DAYS * 365
        out['b_rep'] = br / n
    else:
        out['b_aov'] = out['b_freq_ann'] = out['b_ltv_ann'] = out['b_rep'] = 0.0
    return out


def group_cells(pred):
    return [c for c in CELLS if pred(c)]


def agg(cells, key, period):
    """聚合 n-weighted 派生指标：ltv/freq 用 n×值 加权，aov/rep 用总量口径。"""
    ms = [cell_metrics(c) for c in cells]
    n = sum(m['n'] for m in ms)
    if period == 'w':
        orders = sum(c[5] for c in cells); gmv = sum(c[6] for c in cells); rep = sum(c[7] for c in cells)
        ltv = sum(m['n'] * m['w_ltv_ann'] for m in ms) / n
        freq = sum(m['n'] * m['w_freq_ann'] for m in ms) / n
        rep_rate = rep / n
        # 总量口径AOV/频次（非年化）
        return {'n': n, 'orders': orders, 'gmv': gmv, 'rep': rep,
                'ltv_ann': ltv, 'freq_ann': freq, 'rep_rate': rep_rate,
                'aov': gmv / orders, 'freq_raw': orders / n}
    else:
        orders = sum(c[8] for c in cells); gmv = sum(c[9] for c in cells); rep = sum(c[10] for c in cells)
        ltv = sum(m['n'] * m['b_ltv_ann'] for m in ms) / n if n else 0.0
        freq = sum(m['n'] * m['b_freq_ann'] for m in ms) / n if n else 0.0
        return {'n': n, 'orders': orders, 'gmv': gmv, 'rep': rep,
                'ltv_ann': ltv, 'freq_ann': freq, 'rep_rate': rep / n if n else 0.0,
                'aov': gmv / orders if orders else 0.0, 'freq_raw': orders / n if n else 0.0}


def by_stratum(group, tenure=None, period='w'):
    return {s: agg([c for c in CELLS if c[0] == group and c[1] == s and (tenure is None or c[2] == tenure)],
                   None, period) for s in STRATA}


def fmt(v, nd=1):
    return f'{v:,.{nd}f}'


def pct(v):
    return f'{v * 100:.1f}%'


def write_table(ws, title, headers, rows, widths, header_row=2):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=c, value=h)
    style_header(ws, header_row, len(headers))
    for r, row in enumerate(rows, header_row + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=header_row)
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


# ---------- 附件01：归因分析队列底表 ----------
def build_attachment1():
    wb, ws = new_book()
    ws.title = '队列指标明细'
    headers = ['组', '分层', '时长', 'W活跃买家n', 'W窗口天数', 'W订单', 'W GMV(元)',
               'W复购买家(≥2单)', 'B订单', 'B GMV(元)', 'B复购买家(≥2单)',
               'W客单价(元)', 'W年化频次(单/人/年)', 'W年化LTV(元/人/年)', 'W窗口复购率',
               'B年化频次', 'B年化LTV', 'B窗口复购率']
    rows = []
    for c in CELLS:
        m = cell_metrics(c)
        rows.append([c[0], c[1], c[2] or '—', c[3], c[4], c[5], c[6], c[7],
                     c[8], c[9], c[10],
                     round(m['w_aov'], 1), round(m['w_freq_ann'], 3), round(m['w_ltv_ann'], 1),
                     pct(m['w_rep']), round(m['b_freq_ann'], 3), round(m['b_ltv_ann'], 1),
                     pct(m['b_rep'])])
    # 分组小计行
    for label, pred in [('非会员组小计', lambda c: c[0] == 'NM'),
                        ('会员T3小计', lambda c: c[0] == 'MB' and c[2] == 'T3'),
                        ('会员T2小计', lambda c: c[0] == 'MB' and c[2] == 'T2'),
                        ('会员T1小计', lambda c: c[0] == 'MB' and c[2] == 'T1'),
                        ('会员组小计', lambda c: c[0] == 'MB')]:
        cells = [c for c in CELLS if pred(c)]
        n = sum(c[3] for c in cells); wo = sum(c[5] for c in cells); wg = sum(c[6] for c in cells)
        wr = sum(c[7] for c in cells); bo = sum(c[8] for c in cells); bg = sum(c[9] for c in cells)
        br = sum(c[10] for c in cells)
        ltv = sum(cell_metrics(c)['n'] * cell_metrics(c)['w_ltv_ann'] for c in cells) / n
        fr = sum(cell_metrics(c)['n'] * cell_metrics(c)['w_freq_ann'] for c in cells) / n
        rows.append([label, '—', '—', n, '—', wo, wg, wr, bo, bg, br,
                     round(wg / wo, 1), round(fr, 3), round(ltv, 1), pct(wr / n), '—', '—', '—'])
    write_table(ws, f'棉朵BloomBaby · {TID} · 附件01 会员归因分析队列底表（W={W_START}~{W_END}，B={B_START}~{B_END}）',
                headers, rows, [10, 6, 8, 12, 10, 10, 12, 14, 10, 12, 14, 10, 14, 16, 12, 10, 10, 12])

    ws = wb.create_sheet('分层与时长定义')
    srows = [[s, STRATA[s][0],
              'B期累计消费=0元' if s == 'L0' else
              ('0<B期GMV<800元' if s == 'S1' else '800≤B期GMV<3000元' if s == 'S2' else 'B期GMV≥3000元'),
              '分层依据：基线窗口B期全渠道累计消费GMV（含跨境订单折CNY）'] for s in STRATA]
    trows = [[t, TENURES[t][0],
              'T1窗口≤90天不入归因' if t == 'T1' else
              ('DiD归因队列（B期全部入会前）' if t == 'T2' else '横截面归因队列（B期已是会员期，不用于DiD）'),
              f'入会时长截至{REPORT_DATE}推算'] for t in TENURES]
    write_table(ws, '分层与会员时长定义（权威口径见附件04）',
                ['编码', '定义', '边界', '说明'], srows + [['—', '—', '—', '—']] + trows, [8, 30, 50, 50])

    ws = wb.create_sheet('口径说明')
    orows = [
        ('评价窗口W', f'{W_START}~{W_END}（{W_DAYS}天）', '全部W指标按此窗口；会员指标再取「入会日∩W」子窗口'),
        ('基线窗口B', f'{B_START}~{B_END}（{B_DAYS}天）', '分层依据+前后对照基线'),
        ('活跃买家n', '窗口内≥1笔消费的去重买家', '分母口径：买家级去重，跨渠道合并'),
        ('复购率', '窗口内≥2笔订单的买家数÷活跃买家n', '窗口越短复购率越低，跨窗口比较须注明天数'),
        ('客单价', '窗口GMV÷窗口订单数', '窗口口径，与年化无关'),
        ('购买频次(年化)', '人均订单数÷窗口天数×365', '消除窗口长度差异的可比口径'),
        ('窗口LTV(年化)', '人均GMV÷窗口天数×365', '同上；T1年化值仅供参考不作归因'),
        ('会员窗口', 'max(入会日,W起)~W止', 'T3=365天/T2=91~365天/T1≤90天'),
        ('币种口径', '全渠道订单统一折算人民币(CNY)', '汇率锚点USD/CNY7.10、EUR/CNY7.80、MXN/CNY0.41'),
        ('队列范围', 'W内有≥1笔消费的买家', '不含注册未消费会员（沉睡会员见附件05）'),
    ]
    write_table(ws, '指标口径说明（与附件04一致）', ['口径项', '定义', '备注/边界'], orows, [16, 52, 70])
    save_wb(wb, os.path.join(ATT, '附件01_会员归因分析队列底表.xlsx'))


# ---------- 附件02：全量月度趋势 ----------
def build_attachment2():
    # 24个月 2023-11~2025-10，会员/非会员月度活跃买家、订单、GMV（全量口径，供趋势参考）
    months = []
    y, m = 2023, 11
    for _ in range(24):
        months.append(f'{y}-{m:02d}')
        m += 1
        if m > 12:
            m = 1; y += 1
    GROWTH = 1.014
    SEASON = {1: 1.05, 2: 0.98, 3: 1.03, 4: 1.00, 5: 1.02, 6: 1.20, 7: 1.12, 8: 1.15,
              9: 1.00, 10: 1.03, 11: 1.34, 12: 1.14}
    MB_BASE_B, MB_BASE_N = 3350, 3000      # 月活跃买家基数
    MB_ORD, NM_ORD = 2.55, 1.90            # 人均月订单
    MB_AOV, NM_AOV = 1050.0, 860.0         # 客单价
    rows = []
    for i, mm in enumerate(months):
        seas = SEASON[int(mm[-2:])]
        trend = GROWTH ** i
        mb = round(MB_BASE_B * trend * seas)
        nm = round(MB_BASE_N * trend * seas)
        mo = round(mb * MB_ORD); no = round(nm * NM_ORD)
        mg = round(mo * MB_AOV); ng = round(no * NM_AOV)
        share = mg / (mg + ng)
        rows.append([mm, mb, nm, mo, no, mg, ng, round(share, 4)])
    # 校验：W期（最后12个月）会员GMV占比落在合理区间
    w_rows = rows[-12:]
    w_share = sum(r[5] for r in w_rows) / sum(r[5] + r[6] for r in w_rows)
    assert 0.55 <= w_share <= 0.72, w_share
    wb_, ws = new_book()
    ws.title = '月度趋势'
    write_table(ws, f'棉朵BloomBaby · {TID} · 附件02 全量月度会员/非会员趋势（{months[0]}~{months[-1]}）',
                ['月份', '会员月活跃买家', '非会员月活跃买家', '会员订单数', '非会员订单数',
                 '会员GMV(元)', '非会员GMV(元)', '会员GMV占比'],
                rows, [10, 14, 14, 12, 12, 12, 12, 12])
    ws = wb_.create_sheet('口径说明')
    orows = [
        ('数据范围', '全渠道（独立站/天猫国际/京东国际/TikTok Shop/线下门店）合并', '币种统一折CNY'),
        ('会员身份', '按订单时点会员身份归集', '入会当月起计会员；退会/冻结订单按下单时身份'),
        ('月活跃买家', '当月≥1笔消费的去重买家', '跨月重复计数，年度去重数见附件01'),
        ('与附件01关系', '本表为全量趋势参考；附件01为W活跃买家归因队列', '两口径不同，不要求逐月勾稽'),
        ('季节性', '6~8月纸尿裤/湿巾夏峰、11月双11、12月圣诞、1月年货节', '见BRAND_BIBLE季节锚点'),
    ]
    write_table(ws, '月度趋势口径说明', ['口径项', '定义', '备注'], orows, [14, 60, 60])
    save_wb(wb_, os.path.join(ATT, '附件02_全量月度趋势.xlsx'))
    return w_share


# ---------- 附件03：会员权益清单与成本口径 ----------
def build_attachment3():
    wb, ws = new_book()
    ws.title = '权益清单'
    headers = ['权益编号', '权益名称', '权益内容与发放规则', '成本计量口径', '单位成本', '成本合计(元)', '备注']
    rows = []
    for b in BENEFITS:
        bid, name, rule, issue, use, unit, uc, note = b
        rows.append([bid, name, rule, f'{issue}；{use}', f'{unit}元/{"分" if bid=="B-01" else ("单" if bid=="B-03" else ("人" if bid=="B-04" else "张/单"))}',
                     f'{BENEFIT_COSTS[bid]:,.0f}', note])
    total = sum(BENEFIT_COSTS.values())
    rows.append(['合计', '—', '—', '—', '—', f'{total:,.0f}', '权益总成本（近12个月实发口径）'])
    write_table(ws, f'棉朵BloomBaby · {TID} · 附件03 会员权益清单与成本口径（统计期2024-11~2025-10）',
                headers, rows, [9, 14, 44, 40, 12, 12, 40])
    ws = wb.create_sheet('发放规则明细')
    rrows = [
        ('B-01 消费积分', '会员窗口GMV×5积分/元；每月25日清零上月失效部分；1分=0.01元等值抵扣', '核销分×0.01元'),
        ('B-02 会员优惠券', '月券满200减15/满500减40；生日券满100减20；唤醒券满300减25；有效期30~90天', '核销张数×平均面值12.8元（券面值分档加权）'),
        ('B-03 运费险', '会员包裹自动投保，保额上限500元，承运险企合作价', '实发单数×0.65元/单'),
        ('B-04 生日礼', '生日当月赠品礼包（湿巾+护臀膏小样），线下门店可换购', '实发人数×15元/人'),
        ('B-05 会员日折扣补贴', '每月4个会员日，会员专属85折，差额由品牌补贴', '会员日GMV×补贴率3.2%'),
    ]
    write_table(ws, '各权益发放规则与成本计量口径', ['权益', '发放规则', '成本计量'], rrows, [16, 80, 50])
    ws = wb.create_sheet('成本口径说明')
    crows = [
        ('统计期', '2024-11-01~2025-10-31（与评价窗口W对齐）', '近12个月实发口径'),
        ('成本确认', '按「应发→实发→核销/使用」三级勾稽，成本按实发或核销量计', '应发-实发差异见附件05判例'),
        ('积分成本', '按核销分计（未核销分无成本）', '燃烧率=核销分÷发放分=5.76%'),
        ('券成本', '按核销张数×面值加权均价12.8元', '未核销券不产生成本'),
        ('运费险/生日礼', '按实发量×单位成本', '漏发补发后实发口径'),
        ('会员日补贴', '会员日订单GMV×补贴率3.2%', '补贴率=1-实收85折÷标价折扣差'),
        ('口径边界', '本表只给权益成本总账；单位成本分摊、敏感性与ROI测算属姊妹题T6/T9范围', '本题聚焦行为价值贡献侧'),
    ]
    write_table(ws, '权益成本口径说明', ['口径项', '定义', '备注'], crows, [14, 66, 66])
    save_wb(wb, os.path.join(ATT, '附件03_会员权益清单与成本口径.xlsx'))
    return total


# ---------- 附件04：贡献评估口径与归因规则 ----------
def build_attachment4():
    wb, ws = new_book()
    ws.title = '评估口径'
    rows = [
        ('EV-01', '评价窗口W', f'{W_START}~{W_END}（{W_DAYS}天）', '全部W指标统一窗口；会员指标取入会日∩W子窗口'),
        ('EV-02', '基线窗口B', f'{B_START}~{B_END}（{B_DAYS}天）', '分层依据与前后对照基线；B期366天含闰年2月'),
        ('EV-03', '同口径原则', '会员/非会员同指标、同分母、同窗口才可直接比较', '跨窗口比较必须年化并注明天数'),
        ('EV-04', '分层变量', 'B期累计消费GMV分L0/S1/S2/S3四层', '阈值：0 / <800 / 800~3000 / ≥3000元'),
        ('EV-05', '时长分组', 'T1≤90天、T2 91~365天、T3>365天', '截至{REPORT_DATE}'),
        ('EV-06', '自选择偏差控制', '①分层横截面对比（同B期消费层内比）；②T2分层DiD前后对照', '高消费人群天然更可能入会，未分层raw差不可归因'),
        ('EV-07', '增量归因方法A', 'T3老会员：分层横截面差分（365d↔365d严格同口径）', '增量LTV_s=MB_T3,s-NM_s，按n加权'),
        ('EV-08', '增量归因方法B', 'T2成长会员：分层DiD=（会员W年化-B年化）-（非会员同层W年化-B年化）', '剔除生命周期自然增长，控制残余混杂'),
        ('EV-09', '归因范围', 'T3走方法A、T2走方法B、T1不入归因', 'T1会员窗口≤90天，年化口径不可靠'),
        ('EV-10', '保守系数', f'可归因增量=（A_T3+B_T2)×{ATTRIB_FACTOR}', '折减残余自选择偏差与活动混杂（ACT-01~04）'),
        ('EV-11', '增量GMV口径', '增量年化LTV×归因队列n，汇总为年化增量GMV', '与权益成本（近12月实发）量级对齐说明见口径'),
        ('EV-12', '贡献汇总口径', f'增量毛利=增量GMV×{MARGIN_RATE}；净贡献=增量毛利-权益总成本', '成本侧闭合只到汇总层，明细ROI属T6'),
        ('EV-13', '活动混杂披露', '会员专属活动（附件05）未单独剔除订单', '保守系数覆盖；剔除法敏感性属T6'),
        ('EV-14', '相关性声明', '会员指标高≠会员带来全部增量', '本评估只给可归因下限区间，不作因果断言'),
    ]
    write_table(ws, f'棉朵BloomBaby · {TID} · 附件04 会员体系贡献评估口径与归因规则（EV-01~14）',
                ['规则编号', '规则', '口径/阈值', '说明'], rows, [10, 22, 60, 60])
    ws = wb.create_sheet('边界判例')
    brows = [
        ('L0分层', 'B期无消费的新客单列L0层，不与S1~S3混合', '新客无基线消费，分层对比时与NM-L0同层对照'),
        ('T3的B期', 'T3会员B期已是会员期，其B指标不用于DiD', 'DiD只用T2（B期全部入会前）'),
        ('年化口径', 'T2年化LTV=窗口GMV/n÷天数×365，短窗口放大不确定性', '归因取保守系数折减；T1不年化归因'),
        ('复购率窗口', '复购率随窗口天数变化，T2窗口91~365天不等', 'T2复购率仅按窗口口径列示，不与365天口径直接比'),
        ('活动混杂', '会员专属活动期订单计入会员指标', '保守系数0.7折减；剔除活动期敏感性分析属T6范围'),
        ('渠道币种', '跨境订单按下单日牌价折CNY', '汇率锚点USD7.10/EUR7.80/MXN0.41'),
        ('成本对齐', '权益成本=近12月实发，增量GMV=归因年化', '两者量级可比（会员盘年消费约1.1亿），明细对齐属T6'),
    ]
    write_table(ws, '边界判例与口径声明（复算与评审争议处理基准）', ['判例项', '声明', '处理'], brows, [14, 60, 66])
    save_wb(wb, os.path.join(ATT, '附件04_会员体系贡献评估口径与归因规则.xlsx'))


# ---------- 附件05：权益发放勾稽与运营干预 ----------
def build_attachment5():
    wb, ws = new_book()
    ws.title = '发放勾稽'
    rows = []
    for b in BENEFITS:
        bid, name, rule, issue, use, unit, uc, note = b
        rows.append([bid, name, issue, use, note])
    write_table(ws, f'棉朵BloomBaby · {TID} · 附件05 权益应发-实发-核销勾稽（统计期2024-11~2025-10）',
                ['权益编号', '权益', '应发/发放口径', '实发/核销口径', '勾稽备注'], rows, [9, 14, 44, 40, 56])
    ws = wb.create_sheet('判例记录')
    write_table(ws, '权益发放异常判例（应发-实发勾稽差异处理记录）',
                ['判例编号', '权益/批次', '异常描述', '处理结果', '成本影响'],
                ISSUE_CASES, [10, 18, 56, 60, 30])
    ws = wb.create_sheet('运营干预')
    write_table(ws, '评价窗口内会员专属运营活动（归因混杂披露，EV-13）',
                ['活动编号', '活动', '形式', '覆盖人群', '规模/结果'],
                CAMPAIGNS, [10, 22, 40, 24, 50])
    ws = wb.create_sheet('口径说明')
    orows = [
        ('勾稽链', '应发名单×权益×数量×批次 → 实发回执 → 核销/使用回流', '三单匹配，差异进判例'),
        ('漏发处理', '名单与发放系统不同步导致的漏发，确认后补发并公告', 'CASE-01券/CASE-02运费险/CASE-03生日礼'),
        ('重发处理', '幂等缺陷导致的重复发放，追回成本并修复任务', 'CASE-03生日礼追回1,290元'),
        ('活动披露', '会员专属活动可能抬高会员指标，属归因混杂源', '保守系数0.7覆盖；剔除法属T6'),
        ('沉睡会员', f'注册会员{REGISTERED_MEMBERS:,}人中W活跃买家见附件01，差额为沉睡/未消费会员', '沉睡唤醒见ACT-03'),
    ]
    write_table(ws, '发放勾稽与干预口径说明', ['口径项', '定义', '备注'], orows, [14, 62, 70])
    save_wb(wb, os.path.join(ATT, '附件05_权益发放勾稽与运营干预记录.xlsx'))


# ---------- 交付物 ----------
def build_deliverable(stats):
    wb, ws = new_book()
    ws.title = '总览'
    A = stats['attribution']; C = stats['cost']; CMP = stats['compare']
    rows = [
        ('报告', f'《棉朵BloomBaby会员体系贡献评估报告》· 报告日{REPORT_DATE} · 版本V1.0'),
        ('评价窗口', f'W={W_START}~{W_END}（{W_DAYS}天）；基线B={B_START}~{B_END}（{B_DAYS}天）'),
        ('分析队列', f"W活跃买家：会员{stats['members']['n']:,}人 / 非会员{stats['nonmembers']['n']:,}人；注册会员{REGISTERED_MEMBERS:,}人"),
        ('严格同口径对比', f"T3老会员(365天窗口)vs非会员(365天)：年化LTV {fmt(CMP['t3_vs_nm']['ltv_ann']['member'])} vs {fmt(CMP['t3_vs_nm']['ltv_ann']['nonmember'])}元/人/年（+{CMP['t3_vs_nm']['ltv_ann']['gap_pct']}%）；复购率 {pct(CMP['t3_vs_nm']['rep']['member'])} vs {pct(CMP['t3_vs_nm']['rep']['nonmember'])}"),
        ('自选择偏差', f"会员S3高消费层占比{pct(stats['composition']['会员']['S3'])} vs 非会员{pct(stats['composition']['非会员']['S3'])}；分层后LTV差收窄至{fmt(CMP['stratified_ltv_gap_min'])}~{fmt(CMP['stratified_ltv_gap_max'])}元/人/年"),
        ('增量归因', f"方法A(T3横截面)+方法B(T2 DiD)合计{fmt(A['gross_increment_gmv'])}元/年 ×保守系数{ATTRIB_FACTOR} = 可归因增量GMV {fmt(A['conservative_increment_gmv'])}元/年"),
        ('贡献汇总', f"增量毛利(30%)={fmt(A['increment_margin'])}元；权益总成本={fmt(C['total_cost'])}元；净贡献≈{fmt(A['net_contribution'])}元/年"),
        ('边界声明', 'T1新会员(窗口≤90天)不入归因；活动混杂由保守系数覆盖；成本明细ROI属姊妹题T6'),
    ]
    write_table(ws, '棉朵BloomBaby · 会员体系贡献评估报告 · Sheet1 项目概况与核心结论',
                ['项目', '内容'], rows, [16, 120])

    ws = wb.create_sheet('同口径对比')
    headers = ['对比组', '分层', 'n', '客单价(元)', '年化频次(单/人/年)', '年化LTV(元/人/年)', '复购率', '窗口天数']
    rows = []
    # 严格同口径：T3 vs NM
    for s in STRATA:
        t3 = agg([c for c in CELLS if c[0] == 'MB' and c[2] == 'T3' and c[1] == s], None, 'w')
        nm = agg([c for c in CELLS if c[0] == 'NM' and c[1] == s], None, 'w')
        rows.append([f'T3老会员vs非会员·{s}', STRATA[s][1], f"{t3['n']:,}/{nm['n']:,}",
                     f"{t3['aov']:,.0f}/{nm['aov']:,.0f}", f"{t3['freq_ann']:.2f}/{nm['freq_ann']:.2f}",
                     f"{t3['ltv_ann']:,.0f}/{nm['ltv_ann']:,.0f}",
                     f"{pct(t3['rep_rate'])}/{pct(nm['rep_rate'])}", '365/365'])
    t3a = agg([c for c in CELLS if c[0] == 'MB' and c[2] == 'T3'], None, 'w')
    nma = agg([c for c in CELLS if c[0] == 'NM'], None, 'w')
    rows.append(['T3老会员vs非会员·合计', '—', f"{t3a['n']:,}/{nma['n']:,}",
                 f"{t3a['aov']:,.0f}/{nma['aov']:,.0f}", f"{t3a['freq_ann']:.2f}/{nma['freq_ann']:.2f}",
                 f"{t3a['ltv_ann']:,.0f}/{nma['ltv_ann']:,.0f}",
                 f"{pct(t3a['rep_rate'])}/{pct(nma['rep_rate'])}", '365/365'])
    # T2年化口径
    for s in STRATA:
        t2 = agg([c for c in CELLS if c[0] == 'MB' and c[2] == 'T2' and c[1] == s], None, 'w')
        nm = agg([c for c in CELLS if c[0] == 'NM' and c[1] == s], None, 'w')
        wd = [c[4] for c in CELLS if c[0] == 'MB' and c[2] == 'T2' and c[1] == s][0]
        rows.append([f'T2成长会员vs非会员·{s}', STRATA[s][1], f"{t2['n']:,}/{nm['n']:,}",
                     f"{t2['aov']:,.0f}/{nm['aov']:,.0f}", f"{t2['freq_ann']:.2f}/{nm['freq_ann']:.2f}",
                     f"{t2['ltv_ann']:,.0f}/{nm['ltv_ann']:,.0f}",
                     f"{pct(t2['rep_rate'])}*/{pct(nm['rep_rate'])}", f'{wd}/365*'])
    # T1窗口口径（不年化LTV比较）
    t1a = agg([c for c in CELLS if c[0] == 'MB' and c[2] == 'T1'], None, 'w')
    rows.append(['T1新会员（仅窗口口径）', '—', f"{t1a['n']:,}",
                 f"{t1a['aov']:,.0f}", f"{t1a['freq_ann']:.2f}†", f"{t1a['ltv_ann']:,.0f}†",
                 f"{pct(t1a['rep_rate'])}*", '≤90'])
    write_table(ws, 'Sheet2 会员vs非会员同口径对比（T3=严格365天同窗口；T2=年化口径；T1=仅描述）',
                headers, rows, [26, 30, 14, 18, 20, 22, 18, 10])
    ws.cell(row=len(rows) + 4, column=1, value='注：*/T2复购率为窗口口径（91~365天不等），不与365天口径直接比较；†T1年化值受短窗口放大，仅作参考不入归因（EV-09）。')

    ws = wb.create_sheet('偏差识别与分层')
    rows = []
    for s in STRATA:
        nm = agg([c for c in CELLS if c[0] == 'NM' and c[1] == s], None, 'w')
        t3 = agg([c for c in CELLS if c[0] == 'MB' and c[2] == 'T3' and c[1] == s], None, 'w')
        rows.append([s, STRATA[s][1], f"{nm['n']:,}", f"{t3['n']:,}",
                     pct(nm['n'] / stats['nonmembers']['n']), pct(t3['n'] / stats['members_t3']['n']),
                     f"{nm['ltv_ann']:,.0f}", f"{t3['ltv_ann']:,.0f}",
                     f"{t3['ltv_ann'] - nm['ltv_ann']:+,.0f}"])
    write_table(ws, 'Sheet3 自选择偏差识别：分层构成与同层LTV对比（T3 vs NM）',
                ['分层', '定义', '非会员n', 'T3会员n', '非会员占比', '会员占比', '非会员年化LTV', '会员年化LTV', '同层LTV差'],
                rows, [8, 30, 12, 12, 12, 12, 14, 14, 14])
    ws.cell(row=len(rows) + 4, column=1,
            value='结论：会员在S3高消费层占比显著高于非会员（自选择偏差成立）；同层对比后LTV差由raw差显著收窄，未分层raw差不可直接归因（EV-06）。')

    ws = wb.create_sheet('增量归因')
    headers = ['归因方法', '队列', '分层', 'n', '增量年化LTV(元/人/年)', '增量年化频次(单/人/年)', '增量GMV(元/年)', '口径']
    rows = []
    for s in STRATA:
        a = A['method_a'][s]
        rows.append(['A·分层横截面', 'T3老会员', s, a['n'], f"{a['d_ltv']:+,.1f}", '—', f"{a['d_gmv']:,.0f}", '365d↔365d'])
    rows.append(['A·分层横截面', 'T3老会员', '合计', stats['members_t3']['n'], '—', '—', f"{A['method_a_total']:,.0f}", '—'])
    for s in STRATA:
        b = A['method_b'][s]
        rows.append(['B·分层DiD', 'T2成长会员', s, b['n'], f"{b['d_ltv_did']:+,.1f}", f"{b['d_freq_did']:+,.3f}", f"{b['d_gmv']:,.0f}", '前后对照差分'])
    rows.append(['B·分层DiD', 'T2成长会员', '合计', stats['members_t2']['n'], '—', '—', f"{A['method_b_total']:,.0f}", '—'])
    rows += [
        ['—', '—', '归因前合计(A+B)', stats['members_t3']['n'] + stats['members_t2']['n'], '—', '—', f"{A['gross_increment_gmv']:,.0f}", '—'],
        ['—', '—', f'×保守系数{ATTRIB_FACTOR}', '—', '—', '—', f"{A['conservative_increment_gmv']:,.0f}", 'EV-10'],
        ['—', '—', '增量毛利(30%)', '—', '—', '—', f"{A['increment_margin']:,.0f}", 'EV-12'],
        ['—', '—', '权益总成本', '—', '—', '—', f"{C['total_cost']:,.0f}", '附件03'],
        ['—', '—', '净贡献(毛利-成本)', '—', '—', '—', f"{A['net_contribution']:,.0f}", '—'],
    ]
    write_table(ws, 'Sheet4 增量归因测算（方法A横截面+方法B DiD，保守系数0.7）',
                headers, rows, [18, 12, 8, 10, 20, 20, 16, 16])

    ws = wb.create_sheet('权益成本与贡献')
    rows = [(b[0], b[1], b[2], b[3], b[4], f"{BENEFIT_COSTS[b[0]]:,.0f}") for b in BENEFITS]
    rows.append(['合计', '—', '—', '—', '—', f"{C['total_cost']:,.0f}"])
    write_table(ws, 'Sheet5 权益成本总账与贡献汇总（统计期2024-11~2025-10）',
                ['权益编号', '权益', '发放规则', '应发/实发/核销', '成本计量', '成本合计(元)'], rows, [9, 14, 50, 44, 16, 14])

    ws = wb.create_sheet('口径与边界')
    brows = [
        ('窗口', f'W={W_START}~{W_END}({W_DAYS}d)；B={B_START}~{B_END}({B_DAYS}d)'),
        ('指标', '复购率=≥2单买家/活跃买家；客单价=GMV/订单；频次与LTV按365天年化'),
        ('分层', 'L0无B消费/S1<800/S2 800~3000/S3≥3000元；时长T1≤90/T2 91~365/T3>365天'),
        ('归因', 'A=T3分层横截面差分；B=T2分层DiD；T1不入归因；保守系数0.7'),
        ('局限', '残余自选择偏差、活动混杂(ACT-01~04)、短窗口年化不确定性、相关性≠因果'),
        ('边界', 'T3的B期已是会员期不用于DiD；T2复购率窗口口径不与365天直接比'),
        ('成本', '权益成本=近12月实发口径；增量GMV=归因年化口径；明细ROI属T6'),
        ('币种', '全渠道统一折CNY；汇率锚点USD7.10/EUR7.80/MXN0.41'),
    ]
    write_table(ws, 'Sheet6 口径说明与边界声明', ['项目', '内容'], brows, [12, 110])
    save_wb(wb, os.path.join(DEL, '棉朵BloomBaby会员体系贡献评估报告.xlsx'))


# ---------- 统计与校验 ----------
def compute_stats():
    stats = {}
    stats['members'] = agg(group_cells(lambda c: c[0] == 'MB'), None, 'w')
    stats['nonmembers'] = agg(group_cells(lambda c: c[0] == 'NM'), None, 'w')
    stats['members_t3'] = agg(group_cells(lambda c: c[0] == 'MB' and c[2] == 'T3'), None, 'w')
    stats['members_t2'] = agg(group_cells(lambda c: c[0] == 'MB' and c[2] == 'T2'), None, 'w')
    stats['members_t1'] = agg(group_cells(lambda c: c[0] == 'MB' and c[2] == 'T1'), None, 'w')
    stats['members_b'] = agg(group_cells(lambda c: c[0] == 'MB'), None, 'b')
    stats['nonmembers_b'] = agg(group_cells(lambda c: c[0] == 'NM'), None, 'b')

    # 分层构成
    stats['composition'] = {}
    for g, name in [('NM', '非会员'), ('MB', '会员')]:
        cells = group_cells(lambda c, g=g: c[0] == g)
        n = sum(c[3] for c in cells)
        stats['composition'][name] = {s: sum(c[3] for c in cells if c[1] == s) / n for s in STRATA}

    # 严格同口径对比 T3 vs NM（合计+分层）
    cmp_ = {'t3_vs_nm': {}, 'stratified_ltv_gap_min': 1e18, 'stratified_ltv_gap_max': 0}
    t3, nm = stats['members_t3'], stats['nonmembers']
    cmp_['t3_vs_nm']['ltv_ann'] = {'member': t3['ltv_ann'], 'nonmember': nm['ltv_ann'],
                                   'gap': t3['ltv_ann'] - nm['ltv_ann'],
                                   'gap_pct': round((t3['ltv_ann'] / nm['ltv_ann'] - 1) * 100, 1)}
    cmp_['t3_vs_nm']['rep'] = {'member': t3['rep_rate'], 'nonmember': nm['rep_rate']}
    cmp_['t3_vs_nm']['freq_ann'] = {'member': t3['freq_ann'], 'nonmember': nm['freq_ann']}
    cmp_['t3_vs_nm']['aov'] = {'member': t3['aov'], 'nonmember': nm['aov']}
    # 分层T3 vs NM LTV差
    strat_gaps = {}
    for s in STRATA:
        t3s = agg([c for c in CELLS if c[0] == 'MB' and c[2] == 'T3' and c[1] == s], None, 'w')
        nms = agg([c for c in CELLS if c[0] == 'NM' and c[1] == s], None, 'w')
        gap = t3s['ltv_ann'] - nms['ltv_ann']
        strat_gaps[s] = {'t3_ltv': t3s['ltv_ann'], 'nm_ltv': nms['ltv_ann'], 'gap': gap, 'n_t3': t3s['n']}
        cmp_['stratified_ltv_gap_min'] = min(cmp_['stratified_ltv_gap_min'], gap)
        cmp_['stratified_ltv_gap_max'] = max(cmp_['stratified_ltv_gap_max'], gap)
    cmp_['t3_vs_nm']['stratified'] = strat_gaps
    stats['compare'] = cmp_

    # 增量归因
    A = {}
    # 方法A：T3分层横截面差分（年化LTV差×n）
    method_a = {}; total_a = 0.0
    for s in STRATA:
        t3s = agg([c for c in CELLS if c[0] == 'MB' and c[2] == 'T3' and c[1] == s], None, 'w')
        nms = agg([c for c in CELLS if c[0] == 'NM' and c[1] == s], None, 'w')
        d_ltv = t3s['ltv_ann'] - nms['ltv_ann']
        d_gmv = d_ltv * t3s['n']
        method_a[s] = {'n': t3s['n'], 'd_ltv': d_ltv, 'd_gmv': d_gmv}
        total_a += d_gmv
    # 方法B：T2分层DiD（年化LTV与频次）
    method_b = {}; total_b = 0.0
    for s in STRATA:
        t2w = agg([c for c in CELLS if c[0] == 'MB' and c[2] == 'T2' and c[1] == s], None, 'w')
        t2b = agg([c for c in CELLS if c[0] == 'MB' and c[2] == 'T2' and c[1] == s], None, 'b')
        nmw = agg([c for c in CELLS if c[0] == 'NM' and c[1] == s], None, 'w')
        nmb = agg([c for c in CELLS if c[0] == 'NM' and c[1] == s], None, 'b')
        d_ltv_did = (t2w['ltv_ann'] - t2b['ltv_ann']) - (nmw['ltv_ann'] - nmb['ltv_ann'])
        d_freq_did = (t2w['freq_ann'] - t2b['freq_ann']) - (nmw['freq_ann'] - nmb['freq_ann'])
        d_gmv = d_ltv_did * t2w['n']
        method_b[s] = {'n': t2w['n'], 'd_ltv_did': d_ltv_did, 'd_freq_did': d_freq_did,
                       'd_gmv': d_gmv, 't2_w_ltv': t2w['ltv_ann'], 't2_b_ltv': t2b['ltv_ann'],
                       'nm_w_ltv': nmw['ltv_ann'], 'nm_b_ltv': nmb['ltv_ann']}
        total_b += d_gmv
    gross = total_a + total_b
    conservative = gross * ATTRIB_FACTOR
    margin = conservative * MARGIN_RATE
    cost_total = sum(BENEFIT_COSTS.values())
    A.update({'method_a': method_a, 'method_a_total': total_a,
              'method_b': method_b, 'method_b_total': total_b,
              'gross_increment_gmv': gross, 'conservative_increment_gmv': conservative,
              'increment_margin': margin, 'net_contribution': margin - cost_total})
    stats['attribution'] = A

    stats['cost'] = {'total_cost': cost_total, 'benefits': BENEFIT_COSTS,
                     'registered_members': REGISTERED_MEMBERS,
                     'sleeping_members': REGISTERED_MEMBERS - stats['members']['n']}
    return stats


def validate(stats):
    # 队列规模
    assert stats['members']['n'] == 40200, stats['members']['n']
    assert stats['nonmembers']['n'] == 41260, stats['nonmembers']['n']
    assert stats['members_t3']['n'] == 15720
    assert stats['members_t2']['n'] == 14220
    assert stats['members_t1']['n'] == 10260
    assert stats['members_t3']['n'] + stats['members_t2']['n'] + stats['members_t1']['n'] == stats['members']['n']
    # W窗口天数合法性
    for c in CELLS:
        assert c[0] == 'NM' and c[4] == 365 or c[0] == 'MB'
        if c[0] == 'NM':
            assert c[4] == 365
        elif c[2] == 'T3':
            assert c[4] == 365
        elif c[2] == 'T2':
            assert 91 <= c[4] <= 365
        else:
            assert c[4] <= 90
    # 分层边界一致性：每格 B GMV/n 落在分层区间
    for c in CELLS:
        if c[9] == 0:
            assert c[1] == 'L0', c
        else:
            avg = c[9] / c[3]
            if c[1] == 'S1':
                assert 0 < avg < 800, (c[1], avg)
            elif c[1] == 'S2':
                assert 800 <= avg < 3000, (c[1], avg)
            elif c[1] == 'S3':
                assert avg >= 3000, (c[1], avg)
    # 复购率/频次合理性
    for c in CELLS:
        m = cell_metrics(c)
        assert 0 < m['w_rep'] <= 1 and m['w_freq_ann'] > 0 and m['w_ltv_ann'] > 0
        assert c[7] <= c[3] and c[10] <= c[3]  # 复购买家≤n
        assert c[5] >= c[7] and c[8] >= c[10]
    # 自选择偏差方向：会员S3占比>非会员S3占比
    assert stats['composition']['会员']['S3'] > stats['composition']['非会员']['S3']
    assert stats['composition']['非会员']['S1'] > stats['composition']['会员']['S1']
    # 严格同口径：T3 vs NM 全部365天
    t3, nm = stats['members_t3'], stats['nonmembers']
    assert t3['ltv_ann'] > nm['ltv_ann'] and t3['rep_rate'] > nm['rep_rate']
    # 分层后LTV差仍为正但小于raw差
    raw_gap = t3['ltv_ann'] - nm['ltv_ann']
    gaps = [v['gap'] for v in stats['compare']['t3_vs_nm']['stratified'].values()]
    assert all(g > 0 for g in gaps)
    assert max(gaps) < raw_gap * 1.2  # 分层差不超过raw差量级
    # 归因
    A = stats['attribution']
    assert A['method_a_total'] > 0 and A['method_b_total'] > 0
    assert abs(A['gross_increment_gmv'] - (A['method_a_total'] + A['method_b_total'])) < 1
    assert abs(A['conservative_increment_gmv'] - A['gross_increment_gmv'] * ATTRIB_FACTOR) < 1
    assert abs(A['increment_margin'] - A['conservative_increment_gmv'] * MARGIN_RATE) < 1
    assert abs(A['net_contribution'] - (A['increment_margin'] - stats['cost']['total_cost'])) < 1
    assert stats['cost']['total_cost'] == 1615679.0
    # DiD明细抽查：T2-S3
    b = A['method_b']['S3']
    assert b['d_ltv_did'] > 0 and b['d_freq_did'] > 0
    # 成本勾稽
    assert abs(sum(BENEFIT_COSTS.values()) - 1615679.0) < 1
    print(f"validate OK: 会员{stats['members']['n']:,}/非会员{stats['nonmembers']['n']:,} "
          f"T3LTV={t3['ltv_ann']:,.0f}vs NM={nm['ltv_ann']:,.0f} "
          f"归因GMV={A['gross_increment_gmv']:,.0f} 保守={A['conservative_increment_gmv']:,.0f} "
          f"净贡献={A['net_contribution']:,.0f}")


def write_stats(stats):
    out = {
        'tid': TID,
        'scenario': '棉朵BloomBaby会员体系贡献评估：会员vs非会员复购/客单/频次/LTV同口径对比+自选择偏差分层控制+增量归因+权益成本摘要',
        'meta': {'meta_hit': False, 'ability_options': '', 'ability_pick': [],
                 'note': 'P2题，skill_desc/roles/ability_options留空，领题后回填'},
        'windows': {'W': f'{W_START}~{W_END}({W_DAYS}d)', 'B': f'{B_START}~{B_END}({B_DAYS}d)',
                    'report_date': REPORT_DATE},
        'rules': {'strata': {k: v[0] for k, v in STRATA.items()},
                  'tenures': {k: v[0] for k, v in TENURES.items()},
                  'attrib_factor': ATTRIB_FACTOR, 'margin_rate': MARGIN_RATE},
        'cohorts': {
            'nonmembers': {'n': stats['nonmembers']['n'], 'orders': stats['nonmembers']['orders'],
                           'gmv': stats['nonmembers']['gmv'], 'rep': stats['nonmembers']['rep'],
                           'ltv_ann': round(stats['nonmembers']['ltv_ann'], 1),
                           'freq_ann': round(stats['nonmembers']['freq_ann'], 3),
                           'rep_rate': round(stats['nonmembers']['rep_rate'], 4),
                           'aov': round(stats['nonmembers']['aov'], 1)},
            'members': {'n': stats['members']['n'], 'orders': stats['members']['orders'],
                        'gmv': stats['members']['gmv'], 'rep': stats['members']['rep'],
                        'ltv_ann': round(stats['members']['ltv_ann'], 1),
                        'freq_ann': round(stats['members']['freq_ann'], 3),
                        'rep_rate': round(stats['members']['rep_rate'], 4),
                        'aov': round(stats['members']['aov'], 1)},
            'members_t3': {'n': stats['members_t3']['n'], 'ltv_ann': round(stats['members_t3']['ltv_ann'], 1),
                           'freq_ann': round(stats['members_t3']['freq_ann'], 3),
                           'rep_rate': round(stats['members_t3']['rep_rate'], 4),
                           'aov': round(stats['members_t3']['aov'], 1)},
            'members_t2': {'n': stats['members_t2']['n'], 'ltv_ann': round(stats['members_t2']['ltv_ann'], 1),
                           'freq_ann': round(stats['members_t2']['freq_ann'], 3),
                           'rep_rate': round(stats['members_t2']['rep_rate'], 4)},
            'members_t1': {'n': stats['members_t1']['n'], 'ltv_ann': round(stats['members_t1']['ltv_ann'], 1),
                           'freq_ann': round(stats['members_t1']['freq_ann'], 3),
                           'rep_rate': round(stats['members_t1']['rep_rate'], 4),
                           'note': '窗口≤90天，仅描述不入归因'},
        },
        'composition': {k: {s: round(v, 4) for s, v in d.items()} for k, d in stats['composition'].items()},
        'compare_t3_vs_nm': {
            'ltv_ann': {'member': round(stats['compare']['t3_vs_nm']['ltv_ann']['member'], 1),
                        'nonmember': round(stats['compare']['t3_vs_nm']['ltv_ann']['nonmember'], 1),
                        'gap': round(stats['compare']['t3_vs_nm']['ltv_ann']['gap'], 1),
                        'gap_pct': stats['compare']['t3_vs_nm']['ltv_ann']['gap_pct']},
            'rep_rate': {'member': round(stats['compare']['t3_vs_nm']['rep']['member'], 4),
                         'nonmember': round(stats['compare']['t3_vs_nm']['rep']['nonmember'], 4)},
            'freq_ann': {'member': round(stats['compare']['t3_vs_nm']['freq_ann']['member'], 3),
                         'nonmember': round(stats['compare']['t3_vs_nm']['freq_ann']['nonmember'], 3)},
            'aov': {'member': round(stats['compare']['t3_vs_nm']['aov']['member'], 1),
                    'nonmember': round(stats['compare']['t3_vs_nm']['aov']['nonmember'], 1)},
            'stratified_ltv_gap': {s: round(v['gap'], 1) for s, v in stats['compare']['t3_vs_nm']['stratified'].items()},
        },
        'attribution': {
            'method_a_total_t3': round(stats['attribution']['method_a_total'], 0),
            'method_b_total_t2': round(stats['attribution']['method_b_total'], 0),
            'gross_increment_gmv': round(stats['attribution']['gross_increment_gmv'], 0),
            'conservative_increment_gmv': round(stats['attribution']['conservative_increment_gmv'], 0),
            'increment_margin_30pct': round(stats['attribution']['increment_margin'], 0),
            'net_contribution': round(stats['attribution']['net_contribution'], 0),
            'method_a_by_stratum': {s: {'n': v['n'], 'd_ltv': round(v['d_ltv'], 1), 'd_gmv': round(v['d_gmv'], 0)}
                                    for s, v in stats['attribution']['method_a'].items()},
            'method_b_by_stratum': {s: {'n': v['n'], 'd_ltv_did': round(v['d_ltv_did'], 1),
                                        'd_freq_did': round(v['d_freq_did'], 3), 'd_gmv': round(v['d_gmv'], 0)}
                                    for s, v in stats['attribution']['method_b'].items()},
        },
        'cost': {'total_cost': round(stats['cost']['total_cost'], 0),
                 'benefits': {k: round(v, 0) for k, v in stats['cost']['benefits'].items()},
                 'registered_members': stats['cost']['registered_members'],
                 'sleeping_members': stats['cost']['sleeping_members']},
        'equations': {
            'ltv_ann': '年化LTV=窗口GMV÷n÷窗口天数×365',
            'freq_ann': '年化频次=窗口订单÷n÷窗口天数×365',
            'method_a': '增量GMV_A=Σ_s n_T3,s×(MB_T3,s年化LTV-NM_s年化LTV)',
            'method_b': '增量GMV_B=Σ_s n_T2,s×[(MB_T2 W年化LTV-B年化LTV)-(NM_s W年化LTV-B年化LTV)]',
            'conservative': f'可归因增量=({round(stats["attribution"]["method_a_total"],0)}+{round(stats["attribution"]["method_b_total"],0)})×{ATTRIB_FACTOR}',
            'net': '净贡献=增量GMV×0.7×0.30-权益总成本',
        },
        'boundary_cases': [
            'T3老会员B期已是会员期，其B指标不用于DiD（DiD仅T2，B期全部入会前）',
            'T1新会员窗口≤90天，年化LTV受短窗口放大，不入归因仅描述',
            'T2复购率为窗口口径（91~365天不等），不与365天口径直接比较',
            '分层后同层LTV差仍为正但显著小于raw差，自选择偏差使raw差不可直接归因',
            '会员专属活动（ACT-01~04）未单独剔除订单，保守系数0.7覆盖混杂',
            '权益成本=近12月实发口径，增量GMV=归因年化口径，量级对齐明细属T6',
            '增量归因给可归因下限区间，不作因果断言（相关性≠因果，EV-14）',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(out, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def main():
    stats = compute_stats()
    validate(stats)
    w_share = build_attachment2()
    cost_total = build_attachment3()
    build_attachment4()
    build_attachment5()
    build_attachment1()
    build_deliverable(stats)
    write_stats(stats)
    print(f'done tid={TID} members={stats["members"]["n"]} nonmembers={stats["nonmembers"]["n"]} '
          f'monthly_member_gmv_share={w_share:.3f} benefit_cost={cost_total:,.0f} '
          f'net_contribution={stats["attribution"]["net_contribution"]:,.0f}')


if __name__ == '__main__':
    main()
