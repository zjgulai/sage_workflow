#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037448731823915 制定店铺流量计划（P2 meta_hit=false）
# 场景：棉朵BloomBaby双11战役流量分配——付费/免费/私域配比 + CPC预算倒推闭环。
import json
import os
import sys
from math import ceil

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
PLAN_DATE = '2025-10-20'
CAMPAIGN = '2025双11战役'
TARGET_GMV = 12_000_000.0
TARGET_UV = 1_000_000
TARGET_CVR = 0.05
TARGET_AOV = 240.0
BUDGET_CAP = 1_150_000.0
PAID_ROI_FLOOR = 3.5
UV_COST_REDLINE = 2.90
FREE_OPS_COST = 86_000.0
PRIVATE_OPS_COST = 74_000.0
SEP_DAILY_GMV = 128_000.0
NOV_SEASON_INDEX = 1.34
CAMPAIGN_DAYS = 19


def r2(x):
    return round(float(x) + 1e-9, 2)


def r3(x):
    return round(float(x) + 1e-9, 3)


def r4(x):
    return round(float(x) + 1e-9, 4)


def fill_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)
    ws.freeze_panes = 'A4'


def kv_sheet(ws, title, rows):
    fill_sheet(ws, title, ['项目', '内容'], rows, [24, 120])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


# ============ 渠道计划输入 ============
# group, code, channel, uv, cvr, aov, cpc, valid_uv_rate, evidence
CHANNELS = [
    ('付费', 'PD-SEARCH', '搜索广告（品牌词+类目词）', 150000, 0.050, 250.0, 2.60, 0.95, '品牌词/类目词高意图；承接纸尿裤、奶粉搜索峰值'),
    ('付费', 'PD-FEED', '推荐信息流（人群拉新）', 170000, 0.035, 228.0, 2.20, 0.92, '孕婴人群/加购未购人群扩量；CPC低但转化低'),
    ('付费', 'PD-CONTENT', '内容/直播投流', 100000, 0.042, 240.0, 2.80, 0.90, '直播间与短视频引流；承担新品种草和连带'),
    ('免费', 'FR-SEARCH', '自然搜索', 180000, 0.052, 235.0, None, None, '标题关键词、类目排名、历史搜索资产'),
    ('免费', 'FR-REC', '推荐/猜你喜欢', 130000, 0.040, 220.0, None, None, '平台推荐位与店铺流量承接'),
    ('免费', 'FR-CONTENT', '内容/直播自然流量', 80000, 0.048, 230.0, None, None, '品牌直播、短视频自然分发、达人内容回流'),
    ('私域', 'PV-CRM', '会员CRM/App Push', 100000, 0.078, 260.0, None, None, '会员分层券、加购召回、App Push'),
    ('私域', 'PV-GROUP', '社群/企业微信', 60000, 0.070, 252.0, None, None, '母婴社群团购、顾问式推荐'),
    ('私域', 'PV-STORE', '门店导购/线下会员', 30000, 0.065, 229.0 + 1.0 / 3.0, None, None, '线下门店导购回访与小程序承接'),
]

CHANNEL_ROWS = []
for group, code, name, uv, cvr, aov, cpc, arr, evidence in CHANNELS:
    orders = uv * cvr
    gmv = orders * aov
    row = {
        'group': group, 'code': code, 'name': name, 'uv': uv, 'cvr': cvr, 'aov': aov,
        'orders': orders, 'gmv': gmv, 'cpc': cpc, 'arrival': arr, 'evidence': evidence,
        'clicks': 0, 'cost': 0.0, 'cost_per_uv': 0.0, 'gmv_per_uv': gmv / uv, 'roi': 0.0,
    }
    if cpc is not None:
        row['clicks'] = ceil(uv / arr)
        row['cost'] = row['clicks'] * cpc
        row['cost_per_uv'] = row['cost'] / uv
        row['roi'] = gmv / row['cost']
    CHANNEL_ROWS.append(row)


def aggregate(rows):
    out = {'uv': sum(r['uv'] for r in rows), 'orders': sum(r['orders'] for r in rows),
           'gmv': sum(r['gmv'] for r in rows), 'clicks': sum(r['clicks'] for r in rows),
           'cost': sum(r['cost'] for r in rows)}
    out['cvr'] = out['orders'] / out['uv']
    out['aov'] = out['gmv'] / out['orders']
    out['gmv_per_uv'] = out['gmv'] / out['uv']
    out['cost_per_uv'] = out['cost'] / out['uv'] if out['uv'] else 0
    out['roi'] = out['gmv'] / out['cost'] if out['cost'] else 0
    return out


TOTAL = aggregate(CHANNEL_ROWS)
GROUPS = {g: aggregate([r for r in CHANNEL_ROWS if r['group'] == g]) for g in ['付费', '免费', '私域']}
PAID_ROWS = [r for r in CHANNEL_ROWS if r['group'] == '付费']
FREE_ROWS = [r for r in CHANNEL_ROWS if r['group'] == '免费']
PRIVATE_ROWS = [r for r in CHANNEL_ROWS if r['group'] == '私域']
PAID = GROUPS['付费']
RESERVE = BUDGET_CAP - PAID['cost']
CPC_RESERVE_PCT = BUDGET_CAP / PAID['cost'] - 1
UV_COST_HEADROOM_PCT = UV_COST_REDLINE / PAID['cost_per_uv'] - 1
TOTAL_TRAFFIC_COST = PAID['cost'] + FREE_OPS_COST + PRIVATE_OPS_COST
TOTAL_TRAFFIC_EFFICIENCY = TOTAL['gmv'] / TOTAL_TRAFFIC_COST

# ============ 阶段节奏 ============
# code, phase, dates, days, gmv_weight, uv_weight, gate
PHASES = [
    ('P1', '预售预热/加购蓄水', '2025-10-24~10-31', 8, 0.18, 0.24, '加购率、收藏加购成本、会员预约达标'),
    ('P2', '开门红首峰', '2025-11-01~11-03', 3, 0.34, 0.30, '首峰GMV与库存去化速度、CPC峰值控制'),
    ('P3', '品类日/会员日承接', '2025-11-04~11-08', 5, 0.20, 0.22, '免费流量承接、私域复购与品类轮动'),
    ('P4', '高潮返场/末峰', '2025-11-09~11-11', 3, 0.28, 0.24, '售罄率、ROI底线、尾段预算释放'),
]
PHASE_ROWS = []
for code, name, dates, days, gw, uw, gate in PHASES:
    gmv = TARGET_GMV * gw
    uv = TARGET_UV * uw
    conv = gmv / (uv * TARGET_AOV)
    PHASE_ROWS.append({'code': code, 'name': name, 'dates': dates, 'days': days,
                       'gmv_weight': gw, 'gmv': gmv, 'uv_weight': uw, 'uv': uv,
                       'implied_cvr': conv, 'gate': gate})

# 行=阶段，列=付费/免费/私域；单位UV。行列均闭合。
PHASE_CHANNEL_UV = {
    'P1': {'付费': 90000, '免费': 100000, '私域': 50000},
    'P2': {'付费': 140000, '免费': 110000, '私域': 50000},
    'P3': {'付费': 80000, '免费': 90000, '私域': 50000},
    'P4': {'付费': 110000, '免费': 90000, '私域': 40000},
}
for p in PHASE_ROWS:
    assert sum(PHASE_CHANNEL_UV[p['code']].values()) == p['uv']
for g in GROUPS:
    assert sum(PHASE_CHANNEL_UV[p['code']][g] for p in PHASE_ROWS) == GROUPS[g]['uv']
for p in PHASE_ROWS:
    p['paid_budget'] = PHASE_CHANNEL_UV[p['code']]['付费'] * PAID['cost_per_uv']

# ============ 品类目标、贡献度与售罄约束 ============
# cat, role, share, asp, inventory, action
CATEGORIES = [
    ('纸尿裤', '引流', 0.30, 96.0, 46875, '搜索广告与内容种草主承接；首峰监控缺货尺码'),
    ('奶粉', '利润', 0.24, 240.0, 16000, '会员CRM与搜索品牌词优先；控制低价拉新占比'),
    ('辅食喂养', '利润', 0.16, 75.0, 32000, '品类日连带券与直播间组合装承接'),
    ('洗护个护', '形象', 0.12, 64.0, 30000, '新品形象款内容种草；保持价格纪律'),
    ('玩具益智', '清仓', 0.10, 125.0, 12000, '尾峰返场与满赠清仓；防止挤占核心库存流量'),
    ('出行装备', '形象', 0.08, 300.0, 3765, '高客单形象款；用私域顾问式转化降低CPC依赖'),
]
CAT_ROWS = []
for cat, role, share, asp, inv, action in CATEGORIES:
    gmv = TARGET_GMV * share
    qty = gmv / asp
    sellout = qty / inv
    CAT_ROWS.append({'cat': cat, 'role': role, 'share': share, 'gmv': gmv, 'asp': asp,
                     'qty': qty, 'inventory': inv, 'sellout': sellout, 'action': action})
CAT_TOTAL_QTY = sum(r['qty'] for r in CAT_ROWS)
CAT_TOTAL_INV = sum(r['inventory'] for r in CAT_ROWS)
CAT_TOTAL_SELLOUT = CAT_TOTAL_QTY / CAT_TOTAL_INV

# 品类×流量组UV矩阵；行合计=品类支持UV，列合计=三流量组UV。
CAT_UV = {
    '纸尿裤': {'付费': 145000, '免费': 127000, '私域': 48000},
    '奶粉': {'付费': 82000, '免费': 80000, '私域': 58000},
    '辅食喂养': {'付费': 58000, '免费': 64000, '私域': 38000},
    '洗护个护': {'付费': 45000, '免费': 53000, '私域': 22000},
    '玩具益智': {'付费': 52000, '免费': 33000, '私域': 15000},
    '出行装备': {'付费': 38000, '免费': 33000, '私域': 9000},
}
CAT_UV_SHARE = {'纸尿裤': 0.32, '奶粉': 0.22, '辅食喂养': 0.16, '洗护个护': 0.12, '玩具益智': 0.10, '出行装备': 0.08}
for row in CAT_ROWS:
    cat = row['cat']
    assert sum(CAT_UV[cat].values()) == round(TARGET_UV * CAT_UV_SHARE[cat])
    row['support_uv'] = sum(CAT_UV[cat].values())
for g in GROUPS:
    assert sum(CAT_UV[r['cat']][g] for r in CAT_ROWS) == GROUPS[g]['uv']

# 品类季节指数：基础份额×季节指数归一后=目标贡献份额。
BASE_SHARE = {'纸尿裤': 0.29, '奶粉': 0.25, '辅食喂养': 0.16, '洗护个护': 0.125, '玩具益智': 0.095, '出行装备': 0.08}
SEASON_INDEX = {'纸尿裤': 1.2414, '奶粉': 1.1520, '辅食喂养': 1.2000, '洗护个护': 1.1520, '玩具益智': 1.2632, '出行装备': 1.2000}
SEASON_RAW = {k: BASE_SHARE[k] * SEASON_INDEX[k] for k in BASE_SHARE}
SEASON_TOTAL = sum(SEASON_RAW.values())

# ============ 机械勾稽断言 ============
assert r2(TOTAL['uv']) == TARGET_UV
assert r2(TOTAL['orders']) == 50000
assert r2(TOTAL['gmv']) == TARGET_GMV
assert r4(TOTAL['cvr']) == r4(TARGET_CVR)
assert r2(TOTAL['aov']) == TARGET_AOV
assert r2(GROUPS['付费']['uv']) == 420000 and r2(GROUPS['免费']['uv']) == 390000 and r2(GROUPS['私域']['uv']) == 190000
assert r2(PAID['cost']) == 1128163.2
assert r2(RESERVE) == 21836.8
assert sum(p['gmv'] for p in PHASE_ROWS) == TARGET_GMV
assert sum(p['uv'] for p in PHASE_ROWS) == TARGET_UV
assert r2(sum(p['paid_budget'] for p in PHASE_ROWS)) == r2(PAID['cost'])
assert r2(sum(r['gmv'] for r in CAT_ROWS)) == TARGET_GMV
assert r2(sum(r['share'] for r in CAT_ROWS)) == 1.0
assert all(abs(SEASON_RAW[k] / SEASON_TOTAL - dict((x['cat'], x['share']) for x in CAT_ROWS)[k]) < 0.002 for k in SEASON_RAW)

# ============ 附件01 双11目标与流量口径 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '目标与同比基数'
fill_sheet(ws, f'{BRAND} · 附件01 {CAMPAIGN}目标与流量口径（计划日{PLAN_DATE}）',
           ['口径行', 'UV', '转化率', '订单数', '客单价', 'GMV', '同比/增长说明'],
           [('2024双11实际基数', 800000, '4.5%', 36000, 240.0, 8640000, '同期基数；GMV=800,000×4.5%×240'),
            ('2025双11目标', TARGET_UV, '5.0%', TOTAL['orders'], TARGET_AOV, TARGET_GMV, '目标；GMV=1,000,000×5.0%×240'),
            ('增长分解', '+25.0%', '+0.5pp/+11.1%', '+38.9%', '0.0%', '+38.9%', '1.25×1.111×1.00≈1.389，量价转化三因子闭合'),
            ('季节基线', '—', '—', '—', '—', SEP_DAILY_GMV * NOV_SEASON_INDEX * CAMPAIGN_DAYS, f'9月日均GMV{SEP_DAILY_GMV:,.0f}×11月季节指数{NOV_SEASON_INDEX}×{CAMPAIGN_DAYS}天'),
            ('大促战役权重', '—', '—', '—', '—', TARGET_GMV / (SEP_DAILY_GMV * NOV_SEASON_INDEX * CAMPAIGN_DAYS), '目标GMV/季节基线=3.68×，作为双11战役权重')],
           [22, 14, 14, 12, 12, 16, 72])
ws = wb.create_sheet('指标口径')
fill_sheet(ws, '流量计划指标口径与边界',
           ['指标', '定义/公式', '本题口径边界'],
           [('GMV', '支付口径成交金额=UV×转化率×客单价', '含跨品类订单；按支付成功口径，不扣退款'),
            ('UV', '去重访客数；付费UV为有效落地UV', '付费点击×有效到达率=有效UV；纯点击不直接计入流量目标'),
            ('转化率', '支付订单数/UV', '渠道期望转化率可为计划值；全店订单数须为50,000'),
            ('客单价AOV', 'GMV/支付订单数', '全店目标240元；分渠道AOV由货品组合与私域连带决定'),
            ('CPC', '单次点击成本', '只用于付费媒体；预算=点击量×CPC'),
            ('有效到达率', '有效落地UV/广告点击', '搜索95%、信息流92%、内容直播90%'),
            ('UV成本', '付费消耗/有效付费UV', '全付费红线≤2.90元/UV'),
            ('付费ROI', '付费引导GMV/付费媒体消耗', '战役整体底线≥3.5；子渠道停投线3.0、加投线4.0'),
            ('售罄率', '目标销量/战役可售库存', '用于货品流量联动；纸尿裤/辅食/玩具80%，奶粉/洗护75%，出行装备约85%')],
           [18, 60, 72])
ws = wb.create_sheet('约束与红线')
fill_sheet(ws, '战役约束与预算红线',
           ['约束项', '阈值/规则', '触发动作'],
           [('付费预算上限', f'{BUDGET_CAP:,.0f}元', '任何CPC上涨不得自动突破；先用结构优化吸收'),
            ('付费ROI底线', f'整体ROI≥{PAID_ROI_FLOOR}', '滚动3天预测低于3.5时压缩低意图信息流20%并转高意图搜索/再营销'),
            ('UV成本红线', f'≤{UV_COST_REDLINE:.2f}元/UV', '超过红线即停新增泛人群包，优先保搜索与再营销'),
            ('子渠道ROI分层', '停投线3.0；加投线4.0', '内容/信息流低于3.0停投，搜索高于4.0优先吸收机动预算'),
            ('库存售罄约束', '全品类加权售罄率目标78.5%；出行装备约85%', '预计售罄>85%则限流或换品，<70%则加私域召回/直播排期'),
            ('免费/私域缺口', '任一流量组UV连续2天缺口>8%', '只准动用预算剩余21,836.8元以内的补足量，不得直接上调总盘')],
           [24, 52, 76])
save(wb, ATT, '附件01_双11目标与流量口径.xlsx')

# ============ 附件02 渠道流量与转化基准 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '渠道明细'
rows = []
for r in CHANNEL_ROWS:
    rows.append((r['group'], r['code'], r['name'], r['uv'], f"{r['cvr'] * 100:.1f}%", r['orders'],
                 round(r['aov'], 2), round(r['gmv'], 2), r['evidence']))
fill_sheet(ws, '2025双11九渠道UV-转化-客单-GMV明细',
           ['流量组', '渠道编码', '渠道', '目标UV', '转化率', '订单数', 'AOV', 'GMV', '供给/效率依据'],
           rows, [10, 15, 30, 12, 10, 11, 11, 14, 66])
ws = wb.create_sheet('三组汇总')
rows = []
for g in ['付费', '免费', '私域']:
    d = GROUPS[g]
    rows.append((g, d['uv'], f"{d['uv'] / TOTAL['uv'] * 100:.1f}%", d['orders'], f"{d['cvr'] * 100:.2f}%",
                 round(d['aov'], 2), round(d['gmv'], 2), f"{d['gmv'] / TOTAL['gmv'] * 100:.2f}%",
                 round(d['gmv_per_uv'], 2)))
rows.append(('合计', TOTAL['uv'], '100.0%', TOTAL['orders'], f"{TOTAL['cvr'] * 100:.2f}%", TOTAL['aov'], TOTAL['gmv'], '100.00%', round(TOTAL['gmv_per_uv'], 2)))
fill_sheet(ws, '付费/免费/私域流量配比与贡献闭合',
           ['流量组', 'UV', 'UV占比', '订单数', '转化率', 'AOV', 'GMV', 'GMV占比', 'GMV/UV'],
           rows, [10, 12, 10, 11, 11, 11, 14, 11, 11])
ws = wb.create_sheet('基准与供给依据')
fill_sheet(ws, '2024基准与2025流量供给证据',
           ['项目', '2024基准/资产', '2025计划依据', '对计划的影响'],
           [('全店UV', '2024双11 UV 800,000；付费45%/免费40%/私域15%', '会员资产、搜索排名与内容供给提升，目标UV 1,000,000', '总UV+25%；私域占比提升4pp至19%，付费占比降至42%'),
            ('免费流量', '免费UV约320,000，自然搜索转化高但扩容慢', '搜索词库覆盖纸尿裤/奶粉核心词，直播排期增加至18场', '免费UV锁定390,000；连续2天缺口>8%才允许付费补量'),
            ('私域流量', '私域UV约120,000；导购回访依赖人工', '会员分层券、加购召回、社群团购与门店导购小程序打通', '私域UV锁定190,000；转化率7.34%、AOV253.30元'),
            ('付费流量', '付费UV约360,000，历史ROI约3.2', '只补足总UV缺口420,000；高意图搜索优先，信息流/内容承担拉新', '付费GMV 4,239,600元；预算由CPC倒推而非先给预算'),
            ('转化与客单', '2024转化率4.5%、AOV240元', '私域占比提升+预售加购转化改善0.5pp；价格纪律保持AOV240元', '转化率目标5.0%、AOV目标240元，GMV分解链闭合')],
           [18, 44, 56, 56])
save(wb, ATT, '附件02_渠道流量与转化基准.xlsx')

# ============ 附件03 大促阶段节奏与权重 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '阶段节奏'
rows = []
for p in PHASE_ROWS:
    rows.append((p['code'], p['name'], p['dates'], p['days'], f"{p['gmv_weight'] * 100:.0f}%", p['gmv'],
                 f"{p['uv_weight'] * 100:.0f}%", p['uv'], f"{p['implied_cvr'] * 100:.2f}%", p['gate']))
rows.append(('合计', '全战役', '2025-10-24~11-11', CAMPAIGN_DAYS, '100%', TARGET_GMV, '100%', TARGET_UV, '5.00%', 'GMV/UV/订单全部闭合'))
fill_sheet(ws, '双11四阶段GMV与UV权重拆解',
           ['阶段', '阶段名称', '日期', '天数', 'GMV权重', 'GMV目标', 'UV权重', 'UV目标', '隐含转化率', '阶段门禁'],
           rows, [8, 22, 22, 8, 10, 14, 10, 12, 12, 58])
ws = wb.create_sheet('渠道阶段UV矩阵')
rows = []
for p in PHASE_ROWS:
    d = PHASE_CHANNEL_UV[p['code']]
    rows.append((p['code'], p['name'], d['付费'], d['免费'], d['私域'], sum(d.values()),
                 round(p['paid_budget'], 1)))
rows.append(('合计', '全战役', GROUPS['付费']['uv'], GROUPS['免费']['uv'], GROUPS['私域']['uv'], TOTAL['uv'], round(PAID['cost'], 1)))
fill_sheet(ws, '阶段×流量组UV矩阵与付费预算摊排',
           ['阶段', '阶段名称', '付费UV', '免费UV', '私域UV', 'UV合计', '付费预算摊排(元)'],
           rows, [8, 24, 12, 12, 12, 12, 18])
ws = wb.create_sheet('权重证据')
fill_sheet(ws, '季节指数、大促权重与同比基数证据',
           ['证据项', '数值/权重', '使用方式'],
           [('同比基数', '2024双11 GMV 8,640,000元=800,000UV×4.5%×240元', '2025目标12,000,000元，同比+38.9%'),
            ('增长分解', 'UV +25.0%；转化率4.5%→5.0%（+11.1%）；AOV持平240元', '1.25×1.111×1.00≈1.389，避免只给GMV无拆解'),
            ('季节指数', f'9月日均GMV{SEP_DAILY_GMV:,.0f}元；11月母婴类目季节指数{NOV_SEASON_INDEX}', f'{CAMPAIGN_DAYS}天季节基线={SEP_DAILY_GMV * NOV_SEASON_INDEX * CAMPAIGN_DAYS:,.0f}元'),
            ('大促战役权重', f'目标GMV/季节基线={TARGET_GMV / (SEP_DAILY_GMV * NOV_SEASON_INDEX * CAMPAIGN_DAYS):.2f}×', '解释双11不是日常流量外推，而是战役权重驱动'),
            ('2024阶段GMV权重', 'P1 17% / P2 32% / P3 22% / P4 29%', '2025调整为18%/34%/20%/28%：开门红前移，品类日让位首峰'),
            ('2025阶段UV权重', 'P1 24% / P2 30% / P3 22% / P4 24%', '蓄水期UV权重高于GMV权重；末峰转化效率最高')],
           [24, 58, 70])
ws = wb.create_sheet('阶段控制门')
fill_sheet(ws, '阶段门禁与预算释放规则',
           ['节点', '量化门槛', '达标动作', '未达标动作'],
           [('P1结束', '加购UV≥240,000的90%；搜索CPC≤2.75元；付费消耗≤260,000元', '释放开门红预算376,054.4元', '压缩信息流10%并转向搜索再营销'),
            ('P2结束', '累计GMV≥6,240,000元；整体付费ROI预测≥3.5；纸尿裤预计售罄不超过65%', '保持预算节奏并释放品类日预算', '低于ROI底线则削减低意图信息流20%'),
            ('P3结束', '免费UV完成率≥90%；私域UV完成率≥90%；清仓品类售罄率≥55%', '保留末峰预算295,471.3元', '免费/私域缺口>8%连续2天才用剩余预算补量'),
            ('P4结束', 'GMV 12,000,000元；付费消耗≤1,150,000元；整体售罄率约78.5%', '进入复盘并沉淀人群资产', '未达GMV或售罄异常时按渠道×品类复盘责任')],
           [12, 66, 46, 58])
save(wb, ATT, '附件03_大促阶段节奏与权重.xlsx')

# ============ 附件04 品类货品与售罄约束 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '品类目标与售罄'
rows = []
for r in CAT_ROWS:
    rows.append((r['cat'], r['role'], f"{r['share'] * 100:.0f}%", r['gmv'], r['asp'], r['qty'], r['inventory'],
                 f"{r['sellout'] * 100:.1f}%", r['action']))
rows.append(('合计', '—', '100%', TARGET_GMV, '—', CAT_TOTAL_QTY, CAT_TOTAL_INV, f'{CAT_TOTAL_SELLOUT * 100:.1f}%', '贡献度与售罄勾稽闭合'))
fill_sheet(ws, '品类角色、贡献度与售罄约束',
           ['品类', '品类角色', 'GMV贡献', 'GMV目标', '战役均价ASP', '目标销量', '可售库存', '目标售罄率', '流量动作'],
           rows, [14, 10, 10, 14, 13, 12, 12, 12, 70])
ws = wb.create_sheet('季节指数归一')
rows = []
for r in CAT_ROWS:
    cat = r['cat']
    rows.append((cat, f"{BASE_SHARE[cat] * 100:.1f}%", SEASON_INDEX[cat], SEASON_RAW[cat],
                 f"{SEASON_RAW[cat] / SEASON_TOTAL * 100:.1f}%", f"{r['share'] * 100:.0f}%",
                 '季节归一后与目标贡献份额一致（四舍五入）'))
fill_sheet(ws, '品类基础份额×11月季节指数归一',
           ['品类', '9月基础份额', '11月季节指数', '未归一权重', '归一需求份额', '目标GMV份额', '说明'],
           rows, [14, 12, 13, 13, 14, 13, 60])
ws = wb.create_sheet('品类流量矩阵')
rows = []
for r in CAT_ROWS:
    cat = r['cat']
    d = CAT_UV[cat]
    rows.append((cat, d['付费'], d['免费'], d['私域'], sum(d.values()), f"{sum(d.values()) / TARGET_UV * 100:.0f}%", r['gmv'] / sum(d.values())))
rows.append(('合计', GROUPS['付费']['uv'], GROUPS['免费']['uv'], GROUPS['私域']['uv'], TOTAL['uv'], '100%', TOTAL['gmv'] / TOTAL['uv']))
fill_sheet(ws, '品类×流量组UV分配矩阵（行列闭合）',
           ['品类', '付费UV', '免费UV', '私域UV', '支持UV合计', 'UV份额', 'GMV/支持UV'],
           rows, [14, 12, 12, 12, 13, 10, 14])
ws = wb.create_sheet('库存预警规则')
fill_sheet(ws, '售罄率驱动的流量联动规则',
           ['触发条件', '判断口径', '流量动作', '责任方'],
           [('纸尿裤预计最终售罄率>85%', '按当前支付+加购转化预测库存消耗', '暂停纸尿裤泛人群拉新，流量转奶粉/辅食；搜索只保品牌词', '商品运营+投放'),
            ('奶粉/辅食预计售罄率<70%', 'P3结束时按库存消耗进度预测', '追加会员CRM召回和直播组合装排期；不新增泛流量', '会员运营+直播'),
            ('玩具售罄率<75%且P4开始前库存>4,000件', '清仓库存去化监控', '尾峰改满赠/第二件折扣，信息流只允许再营销人群', '商品运营'),
            ('出行装备售罄率>85%', '高客单库存少，导购预约超库存', '停止付费拉新，改预约制与替代款推荐', '门店导购+商品运营'),
            ('全品类加权售罄率偏离78.5%±5pp', '销量/可售库存加权汇总', '触发跨品类流量重分配评审', '经营委员会')],
           [34, 44, 66, 24])
save(wb, ATT, '附件04_品类货品与售罄约束.xlsx')

# ============ 附件05 付费投放与预算参数 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'CPC预算倒推'
rows = []
for r in PAID_ROWS:
    rows.append((r['name'], r['uv'], f"{r['arrival'] * 100:.0f}%", r['clicks'], r['cpc'], round(r['cost'], 1),
                 round(r['cost_per_uv'], 2), round(r['gmv'], 1), round(r['roi'], 2)))
rows.append(('合计', PAID['uv'], '—', PAID['clicks'], '—', round(PAID['cost'], 1), round(PAID['cost_per_uv'], 2), round(PAID['gmv'], 1), round(PAID['roi'], 2)))
fill_sheet(ws, '付费UV→点击量→CPC预算倒推表',
           ['付费渠道', '有效UV目标', '有效到达率', '所需点击量', 'CPC', '预算/消耗', 'UV成本', 'GMV', 'ROI'],
           rows, [30, 13, 12, 13, 10, 14, 11, 14, 9])
ws = wb.create_sheet('预算汇总与敏感性')
sens_rows = []
for label, mult in [('基准CPC', 1.0), ('CPC+5%', 1.05), ('CPC+10%', 1.10)]:
    cost = PAID['cost'] * mult
    affordable_uv = BUDGET_CAP / (cost / PAID['uv'])
    sens_rows.append((label, round(cost, 1), f"{cost / BUDGET_CAP * 100:.1f}%", round(PAID['gmv'] / cost, 2),
                      round(cost / PAID['uv'], 2), round(affordable_uv), max(0, round(PAID['uv'] - affordable_uv)),
                      '超 cap' if cost > BUDGET_CAP else '在 cap 内'))
fill_sheet(ws, '预算上限、ROI底线与CPC敏感性',
           ['情景', '预算需求', '预算cap使用率', '付费ROI', 'UV成本', 'cap内可买UV', '需削减/转移UV', '判定'],
           sens_rows, [16, 14, 15, 10, 11, 14, 15, 14])
ws = wb.create_sheet('非付费运营成本')
fill_sheet(ws, '免费与私域运营成本口径',
           ['成本项', '金额', '用途', '是否进入付费ROI'],
           [('免费流量内容/搜索运营', FREE_OPS_COST, '18场直播之外的内容制作、搜索词优化、店铺装修与素材测试', '否；计入全流量效率但不计入CPC预算'),
            ('私域触达与权益成本', PRIVATE_OPS_COST, '短信/Push、社群福利、导购回访工具与小程序承接', '否；计入全流量效率但不计入CPC预算'),
            ('付费媒体消耗', round(PAID['cost'], 1), '三个付费渠道CPC倒推预算', '是；付费ROI=4,239,600/1,128,163.2=3.76'),
            ('全流量运营成本', round(TOTAL_TRAFFIC_COST, 1), '付费+免费运营+私域触达总成本', f'全流量GMV/成本={TOTAL_TRAFFIC_EFFICIENCY:.2f}，仅作经营效率参考')],
           [28, 16, 74, 58])
ws = wb.create_sheet('调价与停投规则')
fill_sheet(ws, 'CPC、ROI与库存联动的预算调控规则',
           ['规则', '触发阈值', '动作', '闭环口径'],
           [('搜索加投', '搜索ROI≥4.0且CPC≤2.75', '优先使用21,836.8元剩余预算；单次追加不超过剩余预算30%', '追加后仍须总消耗≤1,150,000元'),
            ('信息流降档', '信息流滚动3天ROI<3.0或CPC涨幅>5%', '消耗降低20%，UV缺口由自然搜索/私域承接；不足再评估', '不得为保UV自动突破预算cap'),
            ('内容直播修正', '内容ROI<3.0或有效到达率<88%', '先改素材与落地页；48小时无改善则降至维护量', '用有效UV而非点击复盘'),
            ('CPC通胀', '全付费CPC上涨>5%', '预算需求1,184,571.4元超过cap，必须转移12,258UV等价预算或降低泛人群', 'cap内ROI仍须≥3.5'),
            ('库存限流', '任一品类预计最终售罄率>85%', '该品类付费拉新降30%，流量转向低售罄高毛利品类', '商品运营每日确认库存快照'),
            ('免费/私域补量', '连续2天UV缺口>8%', '只允许使用预算剩余或内部降档释放额度补量', '补量后复盘免费/私域供给根因')],
           [20, 42, 70, 52])
save(wb, ATT, '附件05_付费投放与预算参数.xlsx')

# ============ 交付物：双11店铺流量作战计划 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '战役总览'
kv_sheet(ws, f'{BRAND} · {CAMPAIGN}店铺流量作战计划（{PLAN_DATE}）', [
    ('战役目标', 'GMV 12,000,000元；UV 1,000,000；转化率5.0%；客单价240元；支付订单50,000笔。'),
    ('同比基数', '2024双11 GMV 8,640,000元=800,000UV×4.5%×240元；2025同比+38.9%。'),
    ('增长拆解', 'UV +25.0%、转化率+0.5pp（相对+11.1%）、AOV持平；1.25×1.111×1.00≈1.389。'),
    ('流量配比', '付费420,000UV/42.0%、免费390,000UV/39.0%、私域190,000UV/19.0%；GMV贡献分别为4,239,600/4,226,800/3,533,600元。'),
    ('预算结论', f'付费预算倒推{PAID["cost"]:,.1f}元，低于cap {BUDGET_CAP:,.0f}元；剩余{RESERVE:,.1f}元仅作受控机动。'),
    ('效率结论', f'付费UV成本{PAID["cost_per_uv"]:.2f}元≤2.90红线；付费ROI{PAID["roi"]:.2f}≥3.5底线；全流量运营成本{TOTAL_TRAFFIC_COST:,.1f}元。'),
    ('差异化定位', '本计划是双11战役口径：先做目标/阶段/库存约束，再倒推付费UV与CPC预算；不是日常搜索/推荐/内容结构诊断。'),
])
ws = wb.create_sheet('GMV分解勾稽')
fill_sheet(ws, 'GMV=流量×转化率×客单价分解链',
           ['层级', 'UV', '转化率', '订单数', '客单价', 'GMV', '勾稽说明'],
           [('2024基数', 800000, '4.5%', 36000, 240.0, 8640000, '历史基数闭合'),
            ('2025目标', TARGET_UV, '5.0%', TOTAL['orders'], TARGET_AOV, TARGET_GMV, '1,000,000×5.0%×240=12,000,000'),
            ('付费', GROUPS['付费']['uv'], f"{GROUPS['付费']['cvr'] * 100:.2f}%", GROUPS['付费']['orders'], round(GROUPS['付费']['aov'], 2), GROUPS['付费']['gmv'], '订单17,650；GMV占35.33%'),
            ('免费', GROUPS['免费']['uv'], f"{GROUPS['免费']['cvr'] * 100:.2f}%", GROUPS['免费']['orders'], round(GROUPS['免费']['aov'], 2), GROUPS['免费']['gmv'], '订单18,400；GMV占35.22%'),
            ('私域', GROUPS['私域']['uv'], f"{GROUPS['私域']['cvr'] * 100:.2f}%", GROUPS['私域']['orders'], round(GROUPS['私域']['aov'], 2), GROUPS['私域']['gmv'], '订单13,950；GMV占29.45%'),
            ('合计校验', TOTAL['uv'], '5.00%', TOTAL['orders'], TOTAL['aov'], TOTAL['gmv'], '420,000+390,000+190,000=1,000,000；17,650+18,400+13,950=50,000')],
           [14, 12, 12, 12, 12, 15, 78])
ws = wb.create_sheet('流量结构配比')
rows = []
for r in CHANNEL_ROWS:
    rows.append((r['group'], r['name'], r['uv'], f"{r['uv'] / TOTAL['uv'] * 100:.1f}%", f"{r['cvr'] * 100:.1f}%",
                 r['orders'], round(r['aov'], 2), round(r['gmv'], 1), round(r['gmv'] / r['uv'], 2)))
fill_sheet(ws, '九渠道流量分配与GMV贡献',
           ['流量组', '渠道', 'UV', 'UV占比', '转化率', '订单', 'AOV', 'GMV', 'GMV/UV'],
           rows, [10, 32, 12, 10, 10, 11, 11, 14, 11])
ws = wb.create_sheet('CPC预算倒推')
rows = []
for r in PAID_ROWS:
    rows.append((r['name'], r['uv'], f"{r['arrival'] * 100:.0f}%", r['clicks'], r['cpc'], round(r['cost'], 1), round(r['cost_per_uv'], 2), round(r['roi'], 2)))
rows.extend([
    ('合计', PAID['uv'], '—', PAID['clicks'], '—', round(PAID['cost'], 1), round(PAID['cost_per_uv'], 2), round(PAID['roi'], 2)),
    ('预算cap校验', '—', '—', '—', '—', BUDGET_CAP, '—', round(PAID['gmv'] / BUDGET_CAP, 2)),
    ('剩余机动预算', '—', '—', '—', '—', round(RESERVE, 1), f'仅覆盖CPC上涨{CPC_RESERVE_PCT * 100:.1f}%', '不得自动追加'),
])
fill_sheet(ws, '付费UV→点击→CPC预算倒推闭环',
           ['渠道/校验', '有效UV', '到达率', '点击量', 'CPC', '消耗/预算', 'UV成本', 'ROI'],
           rows, [30, 12, 10, 12, 10, 16, 20, 16])
ws = wb.create_sheet('阶段节奏预算')
rows = []
for p in PHASE_ROWS:
    d = PHASE_CHANNEL_UV[p['code']]
    rows.append((p['code'], p['name'], p['dates'], p['gmv'], p['uv'], d['付费'], d['免费'], d['私域'], round(p['paid_budget'], 1), f"{p['implied_cvr'] * 100:.2f}%"))
rows.append(('合计', '全战役', '10-24~11-11', TARGET_GMV, TARGET_UV, GROUPS['付费']['uv'], GROUPS['免费']['uv'], GROUPS['私域']['uv'], round(PAID['cost'], 1), '5.00%'))
fill_sheet(ws, '四阶段GMV/UV/预算联动',
           ['阶段', '名称', '日期', 'GMV目标', 'UV目标', '付费UV', '免费UV', '私域UV', '付费预算', '隐含转化率'],
           rows, [8, 22, 20, 14, 12, 11, 11, 11, 14, 12])
ws = wb.create_sheet('品类售罄联动')
rows = []
for r in CAT_ROWS:
    d = CAT_UV[r['cat']]
    rows.append((r['cat'], r['role'], r['gmv'], f"{r['share'] * 100:.0f}%", r['qty'], r['inventory'], f"{r['sellout'] * 100:.1f}%", d['付费'], d['免费'], d['私域'], r['action']))
rows.append(('合计', '—', TARGET_GMV, '100%', CAT_TOTAL_QTY, CAT_TOTAL_INV, f'{CAT_TOTAL_SELLOUT * 100:.1f}%', GROUPS['付费']['uv'], GROUPS['免费']['uv'], GROUPS['私域']['uv'], '行/列/贡献度闭合'))
fill_sheet(ws, '品类角色×售罄×流量组联动表',
           ['品类', '角色', 'GMV目标', '贡献', '销量', '库存', '售罄率', '付费UV', '免费UV', '私域UV', '动作'],
           rows, [14, 9, 14, 8, 10, 10, 10, 10, 10, 10, 62])
ws = wb.create_sheet('监测调控规则')
fill_sheet(ws, '战役期监测指标与调控闭环',
           ['指标', '目标/红线', '频率', '触发动作', '复盘口径'],
           [('GMV完成率', '按四阶段累计18%/52%/72%/100%', '日/四小时', '落后>5pp时先查UV缺口，再查转化与AOV，不直接加预算', 'GMV=UV×CVR×AOV逐环归因'),
            ('有效UV', '总UV 1,000,000；付费420,000', '日', '免费/私域连续2天缺口>8%才补量', '付费只看有效落地UV'),
            ('CPC与UV成本', 'UV成本≤2.90元；CPC上涨>5%预警', '小时/日', '降信息流20%、转搜索再营销；cap内解决', '预算=点击×CPC，不得用点击量替代UV'),
            ('付费ROI', '整体≥3.5；子渠道停投线3.0/加投线4.0', '日/滚动3天', '低于3.5先结构优化；低于3.0停投', 'ROI=付费引导GMV/付费消耗'),
            ('售罄率', '全品类约78.5%；单品类>85%限流/<70%加召回', '日', '品类流量在付费/免费/私域间重分配', '销量=GMV/ASP；售罄率=销量/库存'),
            ('预算消耗', '总消耗≤1,150,000元；阶段预算±10%', '日', '超节奏即冻结新增计划', '基准消耗1,128,163.2元+受控剩余21,836.8元')],
           [18, 42, 12, 70, 54])
ws = wb.create_sheet('组织验收闭环')
fill_sheet(ws, '组织分工与验收闭环',
           ['角色', '职责', '关键交付', '验收标准'],
           [('店铺运营负责人', '战役总目标、跨部门仲裁、阶段门禁', '战役总览与每日经营例会结论', 'GMV/UV/转化/客单四指标同表复核'),
            ('投放经理', '付费计划、CPC与ROI控制', '搜索/信息流/内容三组投放计划', '消耗≤cap、整体ROI≥3.5、UV成本≤2.90'),
            ('内容/搜索运营', '免费流量供给与转化承接', '18场直播排期、搜索词库与大促页面', '免费UV390,000，连续缺口不得>8%'),
            ('会员/私域运营', 'CRM、社群、门店导购触达', '会员分层券、社群排期、导购任务', '私域UV190,000，转化率约7.34%'),
            ('商品运营', '库存、价格与售罄联动', '六品类库存快照与限流/加推清单', '总售罄率约78.5%，出行装备不超85%'),
            ('财务/经营分析', '预算闸口与复盘口径', '预算消耗台账、ROI日报、战役复盘', '12,000,000GMV与1,128,163.2元基准消耗可逐行复算')],
           [22, 48, 54, 56])
save(wb, DEL, '双11店铺流量作战计划.xlsx')

# ============ stats.json 数字自洽证据 ============
stats = {
    'brand': BRAND,
    'plan_date': PLAN_DATE,
    'campaign': CAMPAIGN,
    'target': {
        'gmv': TARGET_GMV, 'uv': TARGET_UV, 'cvr': TARGET_CVR, 'orders': TOTAL['orders'], 'aov': TARGET_AOV,
        'formula': '12000000=1000000×5.0%×240',
        'last_year': {'gmv': 8640000, 'uv': 800000, 'cvr': 0.045, 'orders': 36000, 'aov': 240},
        'growth': {'gmv_pct': TARGET_GMV / 8640000 - 1, 'uv_pct': TARGET_UV / 800000 - 1,
                   'cvr_relative_pct': TARGET_CVR / 0.045 - 1, 'aov_pct': 0.0},
        'season': {'sep_daily_gmv': SEP_DAILY_GMV, 'nov_season_index': NOV_SEASON_INDEX,
                   'campaign_days': CAMPAIGN_DAYS,
                   'seasonal_baseline_gmv': SEP_DAILY_GMV * NOV_SEASON_INDEX * CAMPAIGN_DAYS,
                   'campaign_weight': TARGET_GMV / (SEP_DAILY_GMV * NOV_SEASON_INDEX * CAMPAIGN_DAYS)},
    },
    'traffic_mix': {
        g: {'uv': GROUPS[g]['uv'], 'uv_share': GROUPS[g]['uv'] / TOTAL['uv'], 'orders': GROUPS[g]['orders'],
            'cvr': GROUPS[g]['cvr'], 'aov': GROUPS[g]['aov'], 'gmv': GROUPS[g]['gmv'],
            'gmv_share': GROUPS[g]['gmv'] / TOTAL['gmv'], 'gmv_per_uv': GROUPS[g]['gmv_per_uv']}
        for g in ['付费', '免费', '私域']
    },
    'channels': [{
        'group': r['group'], 'code': r['code'], 'name': r['name'], 'uv': r['uv'], 'cvr': r['cvr'],
        'orders': r['orders'], 'aov': r['aov'], 'gmv': r['gmv'], 'clicks': r['clicks'],
        'cpc': r['cpc'], 'arrival_rate': r['arrival'], 'cost': r['cost'], 'cost_per_uv': r['cost_per_uv'], 'roi': r['roi']}
        for r in CHANNEL_ROWS],
    'paid_budget_backward': {
        'required_paid_uv': GROUPS['付费']['uv'], 'clicks': PAID['clicks'], 'cost': PAID['cost'],
        'cost_per_uv': PAID['cost_per_uv'], 'gmv': PAID['gmv'], 'roi': PAID['roi'],
        'budget_cap': BUDGET_CAP, 'reserve': RESERVE, 'reserve_cpc_inflation_pct': CPC_RESERVE_PCT,
        'uv_cost_redline': UV_COST_REDLINE, 'uv_cost_headroom_pct': UV_COST_HEADROOM_PCT,
        'cap_roi_if_fully_used': PAID['gmv'] / BUDGET_CAP,
        'cpc_plus5_cost': PAID['cost'] * 1.05, 'cpc_plus5_roi': PAID['gmv'] / (PAID['cost'] * 1.05),
        'cpc_plus5_affordable_uv': BUDGET_CAP / ((PAID['cost'] * 1.05) / PAID['uv']),
        'cpc_plus10_cost': PAID['cost'] * 1.10, 'cpc_plus10_roi': PAID['gmv'] / (PAID['cost'] * 1.10),
    },
    'phases': [{
        'code': p['code'], 'name': p['name'], 'dates': p['dates'], 'days': p['days'],
        'gmv_weight': p['gmv_weight'], 'gmv': p['gmv'], 'uv_weight': p['uv_weight'], 'uv': p['uv'],
        'implied_cvr': p['implied_cvr'], 'channel_uv': PHASE_CHANNEL_UV[p['code']], 'paid_budget': p['paid_budget']}
        for p in PHASE_ROWS],
    'categories': [{
        'cat': r['cat'], 'role': r['role'], 'gmv_share': r['share'], 'gmv': r['gmv'], 'asp': r['asp'],
        'qty': r['qty'], 'inventory': r['inventory'], 'sellout': r['sellout'], 'support_uv': r['support_uv'],
        'channel_uv': CAT_UV[r['cat']]}
        for r in CAT_ROWS],
    'category_totals': {'qty': CAT_TOTAL_QTY, 'inventory': CAT_TOTAL_INV, 'sellout': CAT_TOTAL_SELLOUT},
    'traffic_costs': {'free_ops': FREE_OPS_COST, 'private_ops': PRIVATE_OPS_COST,
                       'total_cost': TOTAL_TRAFFIC_COST, 'gmv_per_total_cost': TOTAL_TRAFFIC_EFFICIENCY},
    'closure': {
        'uv': '1000000=420000+390000+190000',
        'orders': '50000=17650+18400+13950',
        'gmv': '12000000=4239600+4226800+3533600',
        'paid_budget': '1128163.2=410527.0+406522.6+311113.6',
        'category_gmv': '12000000=3600000+2880000+1920000+1440000+1200000+960000',
    },
}
with open(os.path.join(HERE, 'stats.json'), 'w', encoding='utf-8') as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print('written: stats.json')
print(f"closure: GMV={TOTAL['gmv']:,.1f}, UV={TOTAL['uv']:,}, orders={TOTAL['orders']:,.0f}, paid_cost={PAID['cost']:,.1f}, ROI={PAID['roi']:.3f}")
