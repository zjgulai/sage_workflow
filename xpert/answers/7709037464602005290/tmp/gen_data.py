#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037464602005290 制定转化实验假设（P1 meta_hit=true）
# 场景：棉朵BloomBaby Shopify US 商详页主图视频化单变量实验假设。
# 本脚本重算并断言：基线CVR、MDE、ICE、样本量、实验时长、护栏阈值与证据加权值。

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

TID = '7709037464602005290'
BASE_DATE = date(2025, 11, 1)
DATA_START = date(2025, 10, 4)
DATA_END = date(2025, 10, 31)
EXP_START = date(2025, 11, 3)
ALPHA = 0.05
POWER = 0.80
SPLIT = 0.50
MDE_REL = 0.08
MIN_WEEK_DAYS = 7

WEEKS = [
    ('W1', '2025-10-04~2025-10-10', 17600, 3168),
    ('W2', '2025-10-11~2025-10-17', 18000, 3294),
    ('W3', '2025-10-18~2025-10-24', 18200, 3222),
    ('W4', '2025-10-25~2025-10-31', 19000, 3420),
]
RAW_TOTAL = 75680
EXCLUDED_TOTAL = RAW_TOTAL - sum(w[2] for w in WEEKS)

DEVICE_ROWS = [
    ('移动端', 50960, 8765, '移动Web占比70.00%；视频自动播放与LCP风险主要在此层'),
    ('桌面端', 21840, 4339, '桌面Web占比30.00%；作为设备异质性观察层'),
]
CHANNEL_ROWS = [
    ('付费社交', 23296, 3556, 'TikTok/Meta素材点击后进入PDP'),
    ('自然搜索', 18200, 3932, '品牌词与纸尿裤品类词'),
    ('Direct/CRM', 16016, 3363, '邮件、短信、直接访问'),
    ('付费搜索', 15288, 2253, 'Google/Bing购物与搜索广告'),
]

HISTORY = [
    ('EXP-2025-0618-FW80', 'FW-80湿巾', 'PDP首屏静图→15秒使用场景视频', 'PDP访客→加购', 0.164, 0.108, 12400, '显著正向', '直接证据', True),
    ('EXP-2025-0722-BF150', 'BF-150防胀气奶瓶', 'PDP首屏静图→20秒防胀气演示视频', 'PDP访客→加购', 0.148, 0.064, 9600, '显著正向', '直接证据', True),
    ('EXP-2025-0819-TK100', 'TK-100早教积木', 'PDP下部新增玩法视频模块', 'PDP访客→加购', 0.112, 0.042, 8400, '不显著', '间接证据', False),
    ('EXP-2025-0909-CM90', 'CM-90护脊床垫', '静图WebP压缩与懒加载', 'PDP访客→加购', 0.098, -0.008, 7200, '无显著差异', '非素材类型证据', False),
]
BENCH = [
    ('BENCH-01', '母婴快消品PDP主图视频化', 'PDP访客→加购', 0.06, 0.12, '平台CRO基准库2025Q3摘录；适合消耗品演示型素材'),
    ('BENCH-02', '高客单耐用品PDP视频化', 'PDP访客→加购', 0.03, 0.08, '耐用品决策链更长；本题仅作下界参照'),
    ('BENCH-03', '首屏视频性能风险', '移动端LCP增量', 0.10, 0.30, '秒；用于护栏阈值，不用于转化提升估计'),
]
COSTS = [
    ('创意脚本与拍摄', 4.0, '同一卖点脚本，不新增价格/文案变量'),
    ('视频剪辑与压缩', 2.0, '12秒、静音、WebM/MP4双格式、首帧poster一致'),
    ('前端替换与降级', 1.5, '仅替换首帧媒体类型，保留原静态poster兜底'),
    ('QA/性能/埋点', 1.0, 'LCP、渲染失败率、事件属性校验'),
    ('实验配置与复核', 0.5, '50/50分流、固定周期、双人复核'),
]

RULES = [
    ('EXP-001', '单变量边界', '唯一自变量是PDP第一张主图的媒体类型：A=静态主图，B=12秒静音自动播放演示视频。价格、文案、CTA、其余图片顺序、页面布局、评价模块均不得同时变更。', '违反则不得按本题结论归因'),
    ('EXP-002', '随机化与分流', '合格PDP访客按第一方匿名访客ID随机分配，A/B各50%；同一访客在实验期保持原组。', 'A50%/B50%'),
    ('EXP-003', '主指标', 'PDP访客→同会话加购转化率=同会话首次加购访客数÷合格PDP访客数。', '分母为合格PDP访客'),
    ('EXP-004', 'MDE', 'MDE采用相对提升8%；p2=p1×1.08。MDE依据直接历史证据加权均值与行业基准中位值，并高于业务行动阈值6%。', '相对8%'),
    ('EXP-005', '样本量公式', '双侧两比例z检验，等比例分组：n/组=⌈(Z(1-α/2)+Z(功效))²×[p1(1-p1)+p2(1-p2)]÷(p2-p1)²⌉。', 'α=0.05，功效=80%'),
    ('EXP-006', '实验时长', '原始天数=⌈n/组÷(日均合格PDP访客×50%)⌉；再向上取完整7天周周期；固定周期内不得因提前显著而停表。', '最短覆盖完整周'),
    ('EXP-007', 'ICE评分', 'ICE=Impact×Confidence×Ease。分项按附件锚点打分；总分≥500为P0优先立项，300~499为P1，<300为P2。', 'P0≥500'),
    ('EXP-008', '护栏', '立即退出率、加购→结算率、移动端LCP、视频渲染失败率任一越线即暂停放量并回滚到A版排查。', '阈值见附件05'),
    ('EXP-009', '边界与ITT', '随机化后按ITT归因；自动播放禁用、低带宽和poster兜底仍留在B组，但必须记录渲染状态。', '不得按实际观看重分组'),
    ('EXP-010', '输出结构', '交付物须含实验假设书、ICE评分卡、样本量推导、时长与排期、护栏与边界判例、口径说明六表。', '六表齐全'),
]
ICE_ANCHORS = [
    ('Impact', '10', 'MDE下日均增量主转化≥50，且实验触达规模≥50,000/28天'),
    ('Impact', '9', 'MDE下日均增量主转化30~49.99，且实验触达规模≥20,000/28天'),
    ('Impact', '8', 'MDE下日均增量主转化20~29.99'),
    ('Impact', '7', 'MDE下日均增量主转化10~19.99'),
    ('Impact', '6', 'MDE下日均增量主转化5~9.99'),
    ('Impact', '5', 'MDE下日均增量主转化<5'),
    ('Confidence', '9', '同SKU+同元素+同指标有直接显著正向证据'),
    ('Confidence', '8', '同类目同变更类型同指标有直接显著正向证据，且行业基准一致'),
    ('Confidence', '7', '跨类目或变更位置相近的间接正向证据'),
    ('Confidence', '5', '无相关历史证据，仅有专家判断'),
    ('Confidence', '4', '同页同指标存在无效或负向先例'),
    ('Ease', '9', '≤5人日，纯素材或文案替换'),
    ('Ease', '8', '6~10人日，创意+前端即可完成，无后端/支付改动'),
    ('Ease', '7', '11~15人日，或需轻量后端配合'),
    ('Ease', '4', '涉及结算、支付、价格或外部供应商'),
]

BOUNDARIES = [
    ('B-01', 'poster兜底', 'B组视频加载失败时显示同一首帧静态poster；按ITT留组，渲染失败计入护栏。'),
    ('B-02', '自动播放禁用/减少动态效果', '仍归B组，降级为点击播放；作为曝光质量分层，不得改分到A组。'),
    ('B-03', '直接进入购物车/结算页', '未浏览PDP则不是合格PDP访客，随机化前排除。'),
    ('B-04', '内部员工/机器人', '按埋点身份与UA规则在随机化前排除；附件02分母已是合格访客。'),
    ('B-05', '跨设备回访', '身份可匹配时保持原组；匿名ID无法匹配时按新访客随机化，并监控重复暴露率。'),
    ('B-06', '同时改价格/文案/CTA', '禁止并入本实验；必须另建互斥流量层或顺延，否则破坏单变量归因。'),
    ('B-07', '流量不足', '只按完整7天倍数延长，不得在 partial week 停表。'),
    ('B-08', '提前显著', '固定14天内不提前停表；第1周/第2周只做新奇效应观察。'),
    ('B-09', '双11窗口重叠', '只用同期A/B对比，不用前后对比；结论外推范围标注为预热+大促混合流量。'),
    ('B-10', 'CDN故障超过30分钟', '暂停实验计时段并复核两组曝光完整性；不得只剔B组故障访客。'),
]

EVENTS = [
    ('pdp_view', 'PDP合格曝光', 'visitor_id/experiment_id/variant/sku/device/channel/entry_ts', '随机化与主指标分母'),
    ('hero_media_rendered', '首屏媒体渲染结果', 'variant/media_type/render_status/fallback_reason/render_ms', '曝光质量与B-01/B-02'),
    ('add_to_cart', '同会话首次加购', 'visitor_id/session_id/sku/ts', '主指标分子'),
    ('checkout_start', '加购后开始结算', 'visitor_id/session_id/ts', '商业质量护栏'),
    ('purchase', '支付成功', 'visitor_id/order_id/ts', '观察指标，不作为本实验主判定'),
    ('video_error', '视频加载或播放错误', 'error_type/network_type/device', '渲染失败率护栏'),
    ('performance_sample', '性能采样', 'lcp_p75/inp_p75/device/network_type', '移动端LCP护栏'),
]


def allocate(total, weights):
    raw = [total * w / sum(weights) for w in weights]
    base = [int(x) for x in raw]
    rem = total - sum(base)
    order = sorted(range(len(raw)), key=lambda i: raw[i] - base[i], reverse=True)
    for i in order[:rem]:
        base[i] += 1
    return base


def pct(x, digits=2):
    return f'{x * 100:.{digits}f}%'


def sec(x, digits=2):
    return f'{x:.{digits}f}s'


def compute():
    q = sum(w[2] for w in WEEKS)
    conv = sum(w[3] for w in WEEKS)
    p1 = conv / q
    p2 = p1 * (1 + MDE_REL)
    delta = p2 - p1
    nd = NormalDist()
    za = nd.inv_cdf(1 - ALPHA / 2)
    zp = nd.inv_cdf(POWER)
    n_val = ((za + zp) ** 2) * (p1 * (1 - p1) + p2 * (1 - p2)) / (delta ** 2)
    n_arm = math.ceil(n_val)
    total_n = n_arm * 2
    daily = q / 28
    raw_days = math.ceil(n_arm / (daily * SPLIT))
    weeks = math.ceil(raw_days / MIN_WEEK_DAYS)
    duration = weeks * MIN_WEEK_DAYS
    end = EXP_START + timedelta(days=duration - 1)
    planned_total = daily * duration
    planned_arm = planned_total * SPLIT
    se = math.sqrt((p1 * (1 - p1) + p2 * (1 - p2)) / planned_arm)
    achieved_power = nd.cdf(delta / se - za)
    direct = [h for h in HISTORY if h[9] and h[7] == '显著正向']
    weighted_direct = sum(h[6] * h[5] for h in direct) / sum(h[6] for h in direct)
    industry_mid = (BENCH[0][3] + BENCH[0][4]) / 2
    daily_inc = daily * delta
    reach_ok = q >= 20000
    impact_score = 9 if 30 <= daily_inc < 50 and reach_ok else None
    confidence_score = 8 if weighted_direct >= MDE_REL and industry_mid >= MDE_REL else None
    effort = sum(c[1] for c in COSTS)
    ease_score = 8 if 6 <= effort <= 10 else None
    ice = impact_score * confidence_score * ease_score
    return {
        'qualified': q, 'conv': conv, 'p1': p1, 'p2': p2, 'delta': delta,
        'za': za, 'zp': zp, 'n_exact': n_val, 'n_arm': n_arm, 'total_n': total_n,
        'daily': daily, 'raw_days': raw_days, 'duration': duration, 'end': end,
        'planned_total': planned_total, 'planned_arm': planned_arm,
        'achieved_power': achieved_power, 'weighted_direct': weighted_direct,
        'industry_mid': industry_mid, 'daily_inc': daily_inc, 'inc_28d': q * delta,
        'inc_14d': planned_total * delta, 'base_14d': planned_total * p1,
        'impact': impact_score, 'confidence': confidence_score, 'ease': ease_score,
        'effort': effort, 'ice': ice, 'band': 'P0优先立项' if ice >= 500 else 'P1/P2',
    }


M = compute()
EXIT_COUNT = 31012
CHECKOUT_COUNT = 8124
EXIT_BASE = EXIT_COUNT / M['qualified']
CHECKOUT_BASE = CHECKOUT_COUNT / M['conv']
LCP_BASE = 2.18
RENDER_BASE = 0.006
EXIT_LIMIT = EXIT_BASE + 0.01
CHECKOUT_LIMIT = CHECKOUT_BASE - 0.01
LCP_LIMIT = LCP_BASE + 0.20
RENDER_LIMIT = 0.02
GUARDS = [
    ('G-01', 'PDP立即退出率', EXIT_COUNT, M['qualified'], EXIT_BASE, 'B-A绝对差>+1.00pp且连续2天同向', f'上限{pct(EXIT_LIMIT)}'),
    ('G-02', '加购→开始结算率', CHECKOUT_COUNT, M['conv'], CHECKOUT_BASE, 'B-A绝对差<-1.00pp且连续2天同向', f'下限{pct(CHECKOUT_LIMIT)}'),
    ('G-03', '移动端LCP p75', None, None, LCP_BASE, 'B组-A组>+0.20s且连续2天同向', f'上限{sec(LCP_LIMIT)}'),
    ('G-04', 'B组视频渲染失败率', None, None, RENDER_BASE, '渲染失败÷B组PDP曝光>2.00%', f'上限{pct(RENDER_LIMIT)}'),
]


def write_table(ws, title, headers, rows, widths):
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


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def build_attachment1():
    wb, ws = new_book()
    ws.title = '实验规则'
    write_table(ws, '棉朵BloomBaby · 附件01 商详页主图视频化实验设计规则（EXP-001~010，唯一判定依据）',
                ['规则编号', '规则名称', '判定口径', '阈值/参数'], RULES, [10, 18, 105, 28])
    ws = wb.create_sheet('ICE评分锚点')
    write_table(ws, 'ICE评分锚点（EXP-007）', ['维度', '分值', '适用条件'], ICE_ANCHORS, [14, 8, 100])
    ws = wb.create_sheet('统计参数')
    rows = [
        ('显著性水平α', ALPHA, '双侧检验'),
        ('统计功效', POWER, '1-β，β=0.20'),
        ('Z(1-α/2)', M['za'], '由标准正态分布反函数计算'),
        ('Z(功效)', M['zp'], '由标准正态分布反函数计算'),
        ('分流比例', SPLIT, 'A/B各50%'),
        ('样本量公式', 'n/组=⌈(Zα+Zβ)²×[p1(1-p1)+p2(1-p2)]÷(p2-p1)²⌉', '等比例两比例z检验'),
    ]
    write_table(ws, '统计参数与公式', ['参数', '数值/公式', '说明'], rows, [22, 70, 46])
    save_wb(wb, os.path.join(ATT, '附件01_实验设计规则与统计口径.xlsx'))


def build_daily_rows():
    weights = [1.00, 0.94, 0.92, 0.95, 1.04, 1.18, 1.12]
    conv_weights = [0.97, 1.04, 0.99, 1.01, 0.94, 1.10, 1.08]
    out = []
    for _, _, q, conv in WEEKS:
        qd = allocate(q, weights)
        cd = allocate(conv, conv_weights)
        for i in range(7):
            d = DATA_START if not out else out[-1]['date'] + timedelta(days=1)
            out.append({'date': d, 'weekday': d.strftime('%a'), 'visitors': qd[i], 'adds': cd[i]})
    ex_weights = [r['visitors'] for r in out]
    excl = allocate(EXCLUDED_TOTAL, ex_weights)
    for r, e in zip(out, excl):
        r['excluded'] = e
        r['raw'] = r['visitors'] + e
    return out


def build_attachment2(daily_rows):
    wb, ws = new_book()
    ws.title = '周度基线'
    rows = [(w, rng, q, c, c / q) for w, rng, q, c in WEEKS]
    rows.append(('合计', '2025-10-04~2025-10-31', M['qualified'], M['conv'], M['p1']))
    write_table(ws, 'NB-DB01商详页28天周度基线（合格PDP访客口径）',
                ['周期', '日期范围', '合格PDP访客', '同会话加购访客', '加购转化率'], rows, [10, 26, 15, 16, 14])
    for row in ws.iter_rows(min_row=3, min_col=5, max_col=5):
        row[0].number_format = '0.00%'
    ws = wb.create_sheet('日度明细')
    rows = [(r['date'].isoformat(), r['weekday'], r['raw'], r['excluded'], r['visitors'], r['adds'], r['adds'] / r['visitors']) for r in daily_rows]
    write_table(ws, '28天日度明细（原始PDP进入→剔除→合格访客）',
                ['日期', '星期', '原始PDP进入', '剔除内部/机器人', '合格PDP访客', '同会话加购访客', '加购转化率'],
                rows, [13, 8, 14, 15, 14, 16, 13])
    for row in ws.iter_rows(min_row=3, min_col=7, max_col=7):
        row[0].number_format = '0.00%'
    ws = wb.create_sheet('设备分层')
    rows = [(n, v, c, v / M['qualified'], c / v, note) for n, v, c, note in DEVICE_ROWS]
    write_table(ws, '设备分层基线', ['设备', '合格PDP访客', '加购访客', '流量占比', '加购转化率', '说明'], rows, [12, 15, 12, 12, 13, 60])
    for row in ws.iter_rows(min_row=3, min_col=4, max_col=5):
        for c in row:
            c.number_format = '0.00%'
    ws = wb.create_sheet('渠道分层')
    rows = [(n, v, c, v / M['qualified'], c / v, note) for n, v, c, note in CHANNEL_ROWS]
    write_table(ws, '渠道分层基线', ['渠道', '合格PDP访客', '加购访客', '流量占比', '加购转化率', '说明'], rows, [14, 15, 12, 12, 13, 56])
    for row in ws.iter_rows(min_row=3, min_col=4, max_col=5):
        for c in row:
            c.number_format = '0.00%'
    ws = wb.create_sheet('口径说明')
    rows = [
        ('数据窗', '2025-10-04~2025-10-31，共28天；每个星期几恰好出现4次'),
        ('合格PDP访客', '浏览NB-DB01 PDP且通过内部/机器人剔除规则的匿名访客；直接进入购物车或结算页不计入'),
        ('主指标分母', '合格PDP访客数，合计72,800'),
        ('主指标分子', '同会话首次点击加入购物车的访客数，合计13,104'),
        ('基线CVR', '13,104÷72,800=18.00%'),
        ('流量质量', f'原始PDP进入{RAW_TOTAL:,}，剔除{EXCLUDED_TOTAL:,}，剔除率{EXCLUDED_TOTAL / RAW_TOTAL:.2%}'),
    ]
    write_table(ws, '附件02口径说明', ['口径项', '说明'], rows, [20, 110])
    save_wb(wb, os.path.join(ATT, '附件02_商详页流量与转化基线.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '历史实验'
    rows = []
    for h in HISTORY:
        treat = h[4] * (1 + h[5])
        rows.append((h[0], h[1], h[2], h[3], h[4], treat, h[5], h[6], h[7], h[8]))
    write_table(ws, '棉朵BloomBaby历史实验结果库（素材与PDP相关）',
                ['实验编号', 'SKU', '变更内容', '主指标', '对照CVR', '处理CVR', '相对提升', 'n/组', '统计结论', '证据类型'],
                rows, [22, 18, 44, 18, 11, 11, 11, 10, 12, 15])
    for row in ws.iter_rows(min_row=3, min_col=5, max_col=7):
        for c in row:
            c.number_format = '0.00%'
    ws = wb.create_sheet('行业基准')
    rows = [(b[0], b[1], b[2], b[3], b[4], (b[3] + b[4]) / 2, '秒' if b[0] == 'BENCH-03' else '相对提升', b[5]) for b in BENCH]
    write_table(ws, '行业基准区间（附件内权威摘录，用于MDE依据而非外部实时检索）',
                ['基准编号', '对象', '指标', '区间下限', '区间上限', '中位值', '单位', '适用说明'], rows,
                [11, 30, 20, 12, 12, 12, 12, 72])
    for r in (3, 4):
        for c in range(4, 7):
            ws.cell(row=r, column=c).number_format = '0.00%'
    ws = wb.create_sheet('证据归纳')
    rows = [
        ('直接显著历史证据', 'EXP-2025-0618-FW80与EXP-2025-0722-BF150', 'n/组加权均值=(12,400×10.8%+9,600×6.4%)÷22,000', M['weighted_direct']),
        ('行业基准中位值', 'BENCH-01母婴快消品PDP主图视频化', '(6%+12%)÷2', M['industry_mid']),
        ('业务行动阈值', '低于该提升不值得替换主图资产', '附件04候选实验卡', 0.06),
        ('MDE选择', '取相对8%', '低于历史直接证据8.88%与行业基准中位值9%，高于业务行动阈值6%', MDE_REL),
    ]
    write_table(ws, '预期效应量证据归纳', ['证据项', '来源', '计算/规则', '数值'], rows, [22, 50, 76, 14])
    for row in ws.iter_rows(min_row=3, min_col=4, max_col=4):
        row[0].number_format = '0.00%'
    save_wb(wb, os.path.join(ATT, '附件03_历史实验与行业基准.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '候选实验卡'
    rows = [
        ('实验编号', 'EXP-PDP-VIDEO-001'),
        ('对象', '棉朵BloomBaby Shopify US · NB-DB01云朵Air纸尿裤NB码商详页'),
        ('问题', '新手父母难以从静态首图判断柔软度、吸收芯体与穿戴贴合度'),
        ('A版对照', '当前第一张静态主图，其余图序不变'),
        ('B版处理', '仅将第一张静态主图替换为12秒静音自动播放演示视频；首帧poster与原静态主图一致'),
        ('唯一自变量', '首屏第一张主图媒体类型'),
        ('主指标', 'PDP访客→同会话加购转化率'),
        ('业务行动阈值', '相对提升≥6%才值得替换主图资产'),
        ('预注册MDE', '相对提升8%'),
        ('禁止混入变量', '价格、折扣、文案、CTA、评价模块、其余图片顺序、页面布局'),
    ]
    write_table(ws, '单变量候选实验卡', ['字段', '内容'], rows, [20, 110])
    ws = wb.create_sheet('实施成本')
    rows = COSTS + [('合计', M['effort'], '6~10人日且仅创意+前端，对应Ease=8')]
    write_table(ws, '实施成本拆解', ['工作项', '人日', '说明'], rows, [28, 10, 84])
    ws = wb.create_sheet('单变量边界')
    rows = [
        ('允许', '首帧媒体类型静态图→视频', '本题唯一自变量'),
        ('允许', '视频压缩、poster兜底、alt文本等价', '属于可实现性与无障碍要求，不改变内容主张'),
        ('禁止', '价格/券/折扣变化', '引入商业变量'),
        ('禁止', '标题、卖点文案、CTA文案变化', '引入信息变量'),
        ('禁止', '其余图片顺序或数量变化', '引入素材结构变量'),
        ('禁止', '评价、信任徽章、页面布局变化', '引入信任或版式变量'),
    ]
    write_table(ws, '单变量边界白名单/黑名单', ['类型', '事项', '归因影响'], rows, [10, 60, 70])
    save_wb(wb, os.path.join(ATT, '附件04_候选实验卡与实施成本.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '埋点事件'
    write_table(ws, '实验埋点事件与必填属性', ['事件名', '定义', '必填属性', '用途'], EVENTS, [24, 28, 72, 42])
    ws = wb.create_sheet('护栏基线')
    rows = []
    for gid, name, num, den, base, trigger, limit in GUARDS:
        base_txt = sec(base) if gid == 'G-03' else pct(base)
        rows.append((gid, name, num if num is not None else '—', den if den is not None else '—', base_txt, trigger, limit))
    write_table(ws, '护栏指标基线与暂停/回滚阈值', ['编号', '护栏指标', '基线分子', '基线分母', '基线值', '触发条件', '阈值'], rows,
                [9, 24, 12, 12, 13, 58, 16])
    ws = wb.create_sheet('实验日历')
    rows = [
        ('数据基准日', '2025-11-01', '使用附件02最近28天数据'),
        ('实验开始', EXP_START.isoformat(), '周一，第一波完整周起点'),
        ('实验结束', M['end'].isoformat(), '周日，覆盖2个完整周'),
        ('第1周', '2025-11-03~2025-11-09', '预热流量5天+双11启动2天'),
        ('第2周', '2025-11-10~2025-11-16', '双11流量7天'),
        ('窗口重叠说明', '双11 2025-11-08起', '同期随机对照可吸收需求水平变化；结论限定为预热+大促混合流量'),
    ]
    write_table(ws, '实验日历与窗口约束', ['节点', '日期/区间', '说明'], rows, [20, 28, 92])
    ws = wb.create_sheet('分流与排除')
    rows = [
        ('分流', '合格PDP访客按匿名访客ID哈希分流，A/B各50%；身份可匹配时跨会话保持原组'),
        ('随机化前排除', '内部员工、机器人、异常刷新、未触发pdp_view的直接购物车/结算访问'),
        ('ITT原则', '随机化后不因视频未播放、poster兜底、低带宽或自动播放禁用而改变组别'),
        ('固定周期', '14天内不提前停表；流量不足只按完整7天倍数延长'),
        ('曝光缺陷监控', 'B组渲染失败率>2%暂停；CDN故障>30分钟暂停计时并复核两组曝光完整性'),
    ]
    write_table(ws, '分流、排除与ITT规则', ['规则项', '口径'], rows, [22, 120])
    save_wb(wb, os.path.join(ATT, '附件05_埋点护栏与实验日历.xlsx'))


def build_deliverable():
    wb, ws = new_book()
    ws.title = '实验假设书'
    hyp = ('因为新手父母难以从静态首图判断纸尿裤的柔软度、吸收芯体与穿戴贴合度；'
           '如果将NB-DB01商详页第一张静态主图替换为12秒静音自动播放演示视频，并保持价格、文案、CTA、页面布局与其余图片不变；'
           '那么PDP访客→同会话加购转化率将相对提升至少8%；以实验期内随机分组合格PDP访客在同会话首次加购的比例衡量。')
    rows = [
        ('实验编号', 'EXP-PDP-VIDEO-001'), ('结构化假设', hyp),
        ('A版对照', '当前第一张静态主图'), ('B版处理', '仅替换为12秒静音自动播放演示视频，poster同帧'),
        ('自变量', '首屏第一张主图媒体类型'), ('因变量', 'PDP访客→同会话加购转化率'),
        ('主指标', '同会话首次加购访客数÷合格PDP访客数'), ('基线p1', pct(M['p1'])),
        ('MDE', f'相对8%；p2={pct(M["p2"])}；绝对差={M["delta"] * 100:.2f}pp'),
        ('统计参数', 'α=0.05双侧；功效80%；A/B各50%'),
        ('样本量', f'n/组={M["n_arm"]:,}；总样本={M["total_n"]:,}'),
        ('实验时长', f'{M["duration"]}天（{EXP_START.isoformat()}~{M["end"].isoformat()}，2个完整周）'),
        ('决策规则', '固定14天后按双侧z检验；显著为正且点估计≥MDE则全量，显著但<MDE进入业务复核，非显著则保留A版并复盘素材质量'),
    ]
    write_table(ws, 'EXP-PDP-VIDEO-001 单变量实验假设书', ['字段', '内容'], rows, [20, 125])
    ws = wb.create_sheet('ICE评分卡')
    rows = [
        ('Impact', 9, f'MDE下日均增量={M["daily"]:,.0f}×{M["delta"] * 100:.2f}pp={M["daily_inc"]:.2f}名加购访客/日，落30~49.99锚点；28天触达{M["qualified"]:,}≥20,000', f'I={M["impact"]}'),
        ('Confidence', 8, f'直接显著历史证据加权均值{pct(M["weighted_direct"])}；行业基准中位值{pct(M["industry_mid"])}；均高于MDE8%，但非同SKU，未达9分', f'C={M["confidence"]}'),
        ('Ease', 8, f'创意4+剪辑2+前端1.5+QA1+配置0.5={M["effort"]:.1f}人日；无后端/支付/价格改动，落6~10人日锚点', f'E={M["ease"]}'),
        ('ICE合计', '', 'ICE=I×C×E', f'{M["impact"]}×{M["confidence"]}×{M["ease"]}={M["ice"]}，{M["band"]}'),
    ]
    write_table(ws, 'ICE评分逐项推导', ['维度', '分值', '推导依据', '结果'], rows, [16, 8, 112, 42])
    ws = wb.create_sheet('样本量推导')
    rows = [
        ('基线p1', f'{M["conv"]:,}÷{M["qualified"]:,}', f'{M["p1"]:.6f}={pct(M["p1"])}'),
        ('MDE', 'p2=p1×(1+8%)', f'p2={M["p2"]:.6f}={pct(M["p2"])}；Δ={M["delta"]:.6f}={M["delta"] * 100:.2f}pp'),
        ('Z值', '标准正态反函数', f'Z(0.975)={M["za"]:.6f}；Z(0.80)={M["zp"]:.6f}'),
        ('n/组', '(Zα+Zβ)²×[p1(1-p1)+p2(1-p2)]÷Δ²', f'未取整={M["n_exact"]:.3f}；⌈⌉={M["n_arm"]:,}'),
        ('总样本', '2×n/组', f'{M["total_n"]:,}'),
        ('原始天数', f'⌈{M["n_arm"]:,}÷({M["daily"]:,.0f}×50%)⌉', f'{M["raw_days"]}天'),
        ('完整周下限', '⌈9÷7⌉×7', f'{M["duration"]}天'),
        ('计划暴露', f'{M["daily"]:,.0f}×14', f'总{M["planned_total"]:,.0f}；每臂{M["planned_arm"]:,.0f}'),
        ('同公式反推功效', '固定14天暴露量', pct(M['achieved_power'], 1)),
    ]
    write_table(ws, '双侧两比例z检验样本量推导（α=0.05，功效80%）', ['步骤', '公式/输入', '结果'], rows, [20, 72, 66])
    ws = wb.create_sheet('时长与排期')
    rows = [
        ('推荐窗口', f'{EXP_START.isoformat()}~{M["end"].isoformat()}', f'{M["duration"]}天，周一至周日×2'),
        ('样本下限', f'{M["raw_days"]}天', '数学下限9天，但不能覆盖完整周'),
        ('完整周约束', '14天', '覆盖工作日/周末与双11启动前后的流量结构'),
        ('周1', '2025-11-03~2025-11-09', '预热5天+双11启动2天'),
        ('周2', '2025-11-10~2025-11-16', '双11期7天'),
        ('流量校验', f'每臂计划{M["planned_arm"]:,.0f}>{M["n_arm"]:,}', '达到样本量要求'),
        ('新奇效应观察', '第1周 vs 第2周分层查看', '只作解释，不提前停表'),
    ]
    write_table(ws, '实验时长下限与排期', ['项目', '日期/数值', '说明'], rows, [20, 36, 90])
    ws = wb.create_sheet('护栏与边界判例')
    rows = [(g[0], g[1], sec(g[4]) if g[0] == 'G-03' else pct(g[4]), g[5], g[6]) for g in GUARDS]
    rows += [(b[0], b[1], '边界判例', b[2], '按EXP-009处理') for b in BOUNDARIES]
    write_table(ws, '护栏指标与边界判例', ['编号', '项目', '基线/类型', '触发或处理', '阈值/规则'], rows, [9, 25, 18, 82, 30])
    ws = wb.create_sheet('口径说明')
    rows = [
        ('主指标', '同会话首次加购访客数÷合格PDP访客数', '分子分母均为去重访客'),
        ('基线', f'13,104÷72,800={pct(M["p1"])}', '附件02合计行'),
        ('MDE', '相对提升8%，不是绝对8pp', f'p2={pct(M["p2"])}，Δ={M["delta"] * 100:.2f}pp'),
        ('样本量', '双侧两比例z检验等比例分组', '公式与Z值见样本量推导表'),
        ('时长', '先算数学下限，再向上取完整7天周周期', f'{M["raw_days"]}天→{M["duration"]}天'),
        ('效应量依据', f'直接历史证据加权{pct(M["weighted_direct"])}；行业基准中位{pct(M["industry_mid"])}', 'MDE取8%'),
        ('外推边界', '实验窗口覆盖预热+双11混合流量', '只用同期A/B对比，不用前后对比'),
    ]
    write_table(ws, '口径说明', ['口径项', '定义/公式', '数值/边界'], rows, [18, 82, 58])
    save_wb(wb, os.path.join(DEL, '商详页主图视频化实验假设书.xlsx'))


def write_stats(daily_rows):
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby Shopify US NB-DB01商详页首屏主图视频化单变量实验假设',
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705056375294480162 ability文本5个条目，去除旧后缀[5/6]后pick全选合成[5/5]',
            'ability_pick': [0, 1, 2, 3, 4],
        },
        'baseline': {
            'window': '2025-10-04~2025-10-31', 'days': 28, 'raw_total': RAW_TOTAL,
            'excluded_total': EXCLUDED_TOTAL, 'qualified_visitors': M['qualified'],
            'add_to_cart_visitors': M['conv'], 'p1': M['p1'], 'daily_qualified': M['daily'],
            'weekly': WEEKS,
            'device': DEVICE_ROWS, 'channel': CHANNEL_ROWS,
            'daily_rows_sum': {'visitors': sum(r['visitors'] for r in daily_rows), 'adds': sum(r['adds'] for r in daily_rows), 'raw': sum(r['raw'] for r in daily_rows)},
        },
        'evidence': {
            'weighted_direct_positive_lift': M['weighted_direct'],
            'industry_midpoint_lift': M['industry_mid'], 'business_action_threshold': 0.06,
            'selected_mde_relative': MDE_REL, 'p2': M['p2'], 'absolute_delta': M['delta'],
        },
        'sample_size': {
            'alpha': ALPHA, 'power': POWER, 'two_sided': True, 'split': SPLIT,
            'z_alpha_2': M['za'], 'z_power': M['zp'], 'n_exact': M['n_exact'],
            'n_per_arm': M['n_arm'], 'total_required': M['total_n'],
            'raw_days': M['raw_days'], 'duration_days': M['duration'],
            'planned_total_exposure': M['planned_total'], 'planned_per_arm': M['planned_arm'],
            'achieved_power_same_approximation': M['achieved_power'],
        },
        'ice': {
            'daily_incremental_at_mde': M['daily_inc'], 'impact': M['impact'],
            'confidence': M['confidence'], 'ease': M['ease'], 'effort_person_days': M['effort'],
            'ice': M['ice'], 'band': M['band'],
        },
        'schedule': {'start': EXP_START.isoformat(), 'end': M['end'].isoformat(), 'duration_days': M['duration'], 'campaign_overlap': '2025-11-08~2025-11-16双11流量占9/14天；同期随机对照设计'},
        'guardrails': {g[0]: {'metric': g[1], 'baseline': g[4], 'trigger': g[5], 'threshold': g[6]} for g in GUARDS},
        'equations': {
            'baseline': '13,104÷72,800=18.00%；日均合格PDP访客=72,800÷28=2,600',
            'mde': 'p2=18.00%×1.08=19.44%；Δ=1.44pp',
            'sample': 'n/组=⌈(1.959964+0.841621)²×[0.18×0.82+0.1944×0.8056]÷0.0144²⌉=11,515；总样本23,030',
            'duration': '⌈11,515÷(2,600×50%)⌉=9天；⌈9÷7⌉×7=14天',
            'ice': 'Impact9×Confidence8×Ease8=576，P0优先立项',
        },
        'boundary_cases': [b[0] for b in BOUNDARIES],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate(daily_rows):
    assert len(daily_rows) == 28
    assert sum(r['visitors'] for r in daily_rows) == 72800
    assert sum(r['adds'] for r in daily_rows) == 13104
    assert sum(r['raw'] for r in daily_rows) == RAW_TOTAL
    assert M['qualified'] == 72800 and M['conv'] == 13104
    assert abs(M['p1'] - 0.18) < 1e-12
    assert abs(M['p2'] - 0.1944) < 1e-12
    assert M['n_arm'] == 11515 and M['total_n'] == 23030
    assert M['daily'] == 2600 and M['raw_days'] == 9 and M['duration'] == 14
    assert M['end'].isoformat() == '2025-11-16'
    assert abs(M['planned_arm'] - 18200) < 1e-9
    assert abs(M['weighted_direct'] - 0.0888) < 1e-12
    assert abs(M['industry_mid'] - 0.09) < 1e-12
    assert M['impact'] == 9 and M['confidence'] == 8 and M['ease'] == 8 and M['ice'] == 576
    assert abs(M['effort'] - 9.0) < 1e-12
    assert sum(v[1] for v in DEVICE_ROWS) == M['qualified']
    assert sum(v[2] for v in DEVICE_ROWS) == M['conv']
    assert sum(v[1] for v in CHANNEL_ROWS) == M['qualified']
    assert sum(v[2] for v in CHANNEL_ROWS) == M['conv']
    assert pct(EXIT_LIMIT) == '43.60%' and pct(CHECKOUT_LIMIT) == '61.00%'
    assert sec(LCP_LIMIT) == '2.38s' and pct(RENDER_LIMIT) == '2.00%'
    assert abs(M['daily_inc'] - 37.44) < 1e-9
    assert abs(M['achieved_power'] - 0.9408822735884801) < 1e-12
    print('validate OK: p1=18.00% MDE=8% n/arm=11,515 duration=14d ICE=576')


def main():
    daily_rows = build_daily_rows()
    validate(daily_rows)
    build_attachment1()
    build_attachment2(daily_rows)
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats(daily_rows)
    print('eligible baseline: 72,800 visitors / 13,104 add-to-cart')


if __name__ == '__main__':
    main()
