#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037461355630377 制定广告预算方案（P2 meta_hit=false）

场景：棉朵BloomBaby 2026年4月月度广告预算盘子编制。
覆盖抖音/快手/小红书/淘宝直通车/京东快车 × 拉新/复购/清库存，
输出常规投放盘、机动金、周度拨付节奏与超支预警线。

产出：attachments/ 5 份 xlsx + deliverables/ 1 份 xlsx（真实 Excel 公式 +
OOXML 缓存值）+ tmp/stats.json。所有关键聚合数字均由本脚本从输入参数实算。
"""
import io
import json
import math
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from datetime import date

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
for _d in (ATT, DEL):
    os.makedirs(_d, exist_ok=True)

TID = '7709037461355630377'
BRAND = '棉朵BloomBaby'
COMPANY = '棉朵（上海）母婴科技有限公司'
BUDGET_MONTH = '2026-04'
BASE_DATE = date(2026, 3, 27)
BASE_DATE_STR = BASE_DATE.isoformat()
SECT_FONT = Font(bold=True, size=11)

# ============================================================
# 1) 输入参数（全部写入附件01~05）
# ============================================================
# 经营与财务约束：预算总盘 = min(现金上限, 环比增长上限, ROI隐含上限)
TOTAL_GMV_TARGET = 18_900_000
AD_GMV_TARGET = 9_450_000
TARGET_BLENDED_ROI = 5.25
MARCH_ACTUAL_SPEND = 1_380_000
MARCH_ACTUAL_ROI = 5.05
CASH_CAP = 1_900_000
MAX_MOM_GROWTH = 0.35
RESERVE_RATIO = 0.12

PLATFORMS = ['抖音', '快手', '小红书', '淘宝直通车', '京东快车']
OBJECTIVES = {
    '拉新': dict(target=10500, unit='有效新客', cost_cap=90.0, strategic=1.10,
                 unit_value=390.0, weekly=[0.24, 0.26, 0.25, 0.25],
                 min_eval_spend=12000,
                 note='新客30日归因GMV口径；母婴耗材首单+30日复购贡献'),
    '复购': dict(target=12600, unit='复购订单', cost_cap=31.0, strategic=1.00,
                 unit_value=230.0, weekly=[0.20, 0.23, 0.27, 0.30],
                 min_eval_spend=8000,
                 note='复购订单30日归因GMV口径；会员召回与品类券承接'),
    '清库存': dict(target=18000, unit='清库存件数', cost_cap=17.0, strategic=1.05,
                   unit_value=None, weekly=[0.18, 0.22, 0.27, 0.33],
                   min_eval_spend=6000,
                   note='单位成果价值按附件03目标清货加权ASP实算'),
}
OBJECTIVE_ORDER = ['拉新', '复购', '清库存']
WEEKS = [
    dict(code='W1', period='2026-04-01~2026-04-07', short='W1 4/1-4/7'),
    dict(code='W2', period='2026-04-08~2026-04-14', short='W2 4/8-4/14'),
    dict(code='W3', period='2026-04-15~2026-04-21', short='W3 4/15-4/21'),
    dict(code='W4', period='2026-04-22~2026-04-30', short='W4 4/22-4/30'),
]

# 平台×目标效率基准。predicted_cpa 为4月预测CPA，fit 为目标适配系数。
CELL_INPUT = [
    # platform, objective, march_cpa, predicted_cpa, fit, near28_spend, near28_outcome, note
    ('抖音', '拉新', 76.0, 74.0, 1.30, 318000, 4184, '短视频种草+直播转化双链路，新客规模最大的效果平台'),
    ('快手', '拉新', 84.0, 82.0, 1.05, 166000, 1976, '下沉家庭客群稳定，适合纸尿裤/湿巾组合拉新'),
    ('小红书', '拉新', 92.0, 88.0, 1.20, 151000, 1641, '内容搜索与种草承接强，转化CPA高于站内但新客质量高'),
    ('淘宝直通车', '拉新', 84.0, 80.0, 0.90, 128000, 1524, '站内搜索拉新，承接明确但增量弹性中等'),
    ('京东快车', '拉新', 88.0, 84.0, 0.85, 119000, 1352, '站内商超人群拉新，适合标品补货心智'),
    ('抖音', '复购', 35.0, 34.0, 0.85, 72000, 2057, '直播间老客召回可用，但复购效率弱于站内搜索'),
    ('快手', '复购', 31.0, 30.0, 1.00, 69000, 2226, '老粉复购与社群联动稳定'),
    ('小红书', '复购', 47.0, 45.0, 0.65, 28000, 596, '内容触点适合辅助复购，不作为主消耗阵地'),
    ('淘宝直通车', '复购', 25.0, 24.0, 1.35, 118000, 4720, '搜索+购物车召回强，复购主阵地'),
    ('京东快车', '复购', 27.0, 26.0, 1.25, 101000, 3741, '京东超市复购与囤货心智强'),
    ('抖音', '清库存', 16.0, 15.0, 1.15, 78000, 4875, '直播清仓场次可快速放量'),
    ('快手', '清库存', 17.0, 16.0, 1.05, 59000, 3471, '价格敏感人群适配组合清仓'),
    ('小红书', '清库存', 27.0, 25.0, 0.50, 12000, 444, '只保留低成本搜索承接，不做大规模清仓'),
    ('淘宝直通车', '清库存', 14.0, 13.0, 1.25, 93000, 6643, '站内搜索清仓效率最高'),
    ('京东快车', '清库存', 15.0, 14.0, 1.20, 84000, 5600, '京东超市囤货券配合清仓效率稳定'),
]

PLATFORM_DATA = {
    '抖音': dict(monthly_cap=420000, min_budget=250000, role='拉新主阵地+直播清仓辅助',
                 risk='流量成本波动大，需日维度监控CPA与直播间承接'),
    '快手': dict(monthly_cap=340000, min_budget=200000, role='家庭客群拉新+复购补充',
                 risk='人群边际重叠，需控制与抖音重复触达'),
    '小红书': dict(monthly_cap=250000, min_budget=120000, role='内容种草+高质量新客补充',
                 risk='直接转化链路长，清库存只保留低成本搜索承接'),
    '淘宝直通车': dict(monthly_cap=380000, min_budget=220000, role='站内搜索复购与清库存主阵地',
                 risk='品牌词挤占需单列监控，不得用品牌词低成本美化CPA'),
    '京东快车': dict(monthly_cap=350000, min_budget=200000, role='京东超市复购与囤货清仓',
                 risk='月末券后价波动，需同步毛利底线'),
}

# 清库存货盘。target 合计必须为18,000件。
INVENTORY = [
    dict(sku='NB-DB01-S', name='日用纸尿裤S码清仓包', stock=5200, target=3600, asp=89.0, cost=54.0,
         weekly_natural=610, reason='S码新旧包装切换，旧包装需4月退出'),
    dict(sku='NB-DB02-M', name='日用纸尿裤M码清仓包', stock=4300, target=3200, asp=92.0, cost=57.0,
         weekly_natural=520, reason='M码库存周转高于类目健康线'),
    dict(sku='NB-LL02-XL', name='拉拉裤XL码清仓包', stock=3900, target=2800, asp=99.0, cost=61.0,
         weekly_natural=430, reason='XL码版型升级前库存释放'),
    dict(sku='FW-80-6', name='柔湿巾80抽6包装', stock=4600, target=3300, asp=69.0, cost=38.0,
         weekly_natural=560, reason='湿巾组合装占用仓容，需降低库龄'),
    dict(sku='BC-220', name='奶瓶果蔬清洗剂补充装组合', stock=3000, target=2200, asp=75.0, cost=41.0,
         weekly_natural=320, reason='补充装规格调整，旧条码清理'),
    dict(sku='BB-CREAM-02', name='婴儿护臀膏双支装', stock=4200, target=2900, asp=79.0, cost=43.0,
         weekly_natural=390, reason='双支装季节库存，避免进入临期区间'),
]

RESERVE_POOLS = [
    dict(name='效果加码池', share=0.48, marginal_roi=4.8,
         trigger='任一平台×目标单元连续2天ROI≥6.0且CPA不高于黄色线，单池单次追加不超过40,000元',
         owner='广告投放经理+财务BP双审', unused='未触发部分月末自动回收'),
    dict(name='清库存冲刺池', share=0.32, marginal_roi=4.2,
         trigger='W2末目标清货完成率<55%或库龄>45天SKU占比仍高于35%，优先加淘宝直通车/京东快车',
         owner='广告投放经理+商品运营负责人双审', unused='清货达标后不再启用'),
    dict(name='风险修复池', share=0.20, marginal_roi=3.6,
         trigger='平台审核波动、素材疲劳或CPA突破红色线导致计划暂停时，用于替补流量与素材重测',
         owner='品牌营销中心投放负责人审批', unused='不得用于弥补无证据超支'),
]
RESERVE_WEEK_AUTH = [0.00, 0.20, 0.35, 0.45]

EVENTS = [
    ('2026-04-01~2026-04-03', '春季新风尚', '拉新+5%', '抖音/小红书内容搜索提升，保持常规拉新投入'),
    ('2026-04-08', '会员召回日', '复购+8%', '淘宝直通车/京东快车复购计划提前加价'),
    ('2026-04-15', '品类券发放', '复购+10%、清库存+6%', 'W3复购权重上升，清库存开始进入冲刺'),
    ('2026-04-24~2026-04-26', '亲子囤货节', '拉新+8%、清库存+12%', 'W4清库存冲刺主窗口'),
    ('2026-04-28~2026-04-30', '月末会员日', '复购+15%、清库存+9%', '月末复购与库存出清双峰值'),
]

# ============================================================
# 2) 自下而上计算
# ============================================================
def largest_remainder(values, total):
    """dict values -> 整数分配，合计严格等于total。尾差按小数部分从大到小补足。"""
    floors = {k: math.floor(v) for k, v in values.items()}
    rem = int(round(total - sum(floors.values())))
    order = sorted(values, key=lambda k: (values[k] - floors[k], k), reverse=True)
    out = dict(floors)
    for k in order[:rem]:
        out[k] += 1
    return out


def largest_remainder_list(values, total):
    floors = [math.floor(v) for v in values]
    rem = int(round(total - sum(floors)))
    order = sorted(range(len(values)), key=lambda i: (values[i] - floors[i], i), reverse=True)
    out = list(floors)
    for i in order[:rem]:
        out[i] += 1
    return out


def round_matrix_to_margins(x, row_totals, col_totals):
    """把连续矩阵按行列边际取整，行和与列和严格等于给定整数边际。"""
    n, m = len(x), len(x[0])
    floored = [[math.floor(v) for v in row] for row in x]
    row_def = [row_totals[i] - sum(floored[i]) for i in range(n)]
    col_def = [col_totals[j] - sum(floored[i][j] for i in range(n)) for j in range(m)]
    out = [row[:] for row in floored]
    for _ in range(10000):
        if sum(row_def) == 0 and sum(col_def) == 0:
            break
        best = None
        for i in range(n):
            if row_def[i] <= 0:
                continue
            for j in range(m):
                if col_def[j] <= 0:
                    continue
                frac = x[i][j] - floored[i][j]
                key = (frac, x[i][j], -i, -j)
                if best is None or key > best[0]:
                    best = (key, i, j)
        if best is None:
            raise ValueError(f'矩阵取整无可行单元: row_def={row_def}, col_def={col_def}')
        _, i, j = best
        out[i][j] += 1
        row_def[i] -= 1
        col_def[j] -= 1
    if sum(row_def) or sum(col_def):
        raise ValueError('矩阵取整未收敛')
    return out


# 清库存单位成果价值：目标清货加权ASP。
inventory_target_units = sum(r['target'] for r in INVENTORY)
inventory_target_gmv = sum(r['target'] * r['asp'] for r in INVENTORY)
inventory_margin_amount = sum(r['target'] * (r['asp'] - r['cost']) for r in INVENTORY)
inventory_weighted_asp = inventory_target_gmv / inventory_target_units
inventory_margin_per_unit = inventory_margin_amount / inventory_target_units
OBJECTIVES['清库存']['unit_value'] = inventory_weighted_asp
assert inventory_target_units == OBJECTIVES['清库存']['target']

# 预算总盘约束。
roi_implied_cap = AD_GMV_TARGET / TARGET_BLENDED_ROI
growth_cap = MARCH_ACTUAL_SPEND * (1 + MAX_MOM_GROWTH)
cap_options = {
    '现金预算上限': CASH_CAP,
    '环比增长上限': growth_cap,
    'ROI隐含上限': roi_implied_cap,
}
TOTAL_BUDGET = int(round(min(cap_options.values())))
BINDING_CONSTRAINT = min(cap_options, key=cap_options.get)
RESERVE_AMOUNT = int(round(TOTAL_BUDGET * RESERVE_RATIO))
BASE_BUDGET = TOTAL_BUDGET - RESERVE_AMOUNT

# 目标需求权重与常规盘目标分配。
objective_demand = {
    o: OBJECTIVES[o]['target'] * OBJECTIVES[o]['cost_cap'] * OBJECTIVES[o]['strategic']
    for o in OBJECTIVE_ORDER
}
total_objective_demand = sum(objective_demand.values())
objective_weight = {o: objective_demand[o] / total_objective_demand for o in OBJECTIVE_ORDER}
objective_alloc = largest_remainder(
    {o: BASE_BUDGET * objective_weight[o] for o in OBJECTIVE_ORDER}, BASE_BUDGET
)

# 平台×目标分配：score=(目标成本上限/平台预测CPA)×目标适配系数。
CELLS = []
for platform, objective, march_cpa, pred_cpa, fit, near28_spend, near28_outcome, note in CELL_INPUT:
    eff = OBJECTIVES[objective]['cost_cap'] / pred_cpa
    score = eff * fit
    CELLS.append(dict(platform=platform, objective=objective, march_cpa=march_cpa,
                      predicted_cpa=pred_cpa, fit=fit, efficiency=eff, score=score,
                      near28_spend=near28_spend, near28_outcome=near28_outcome, note=note))

cell_alloc = {}
cell_theory = {}
cell_score_share = {}
for obj in OBJECTIVE_ORDER:
    subset = [c for c in CELLS if c['objective'] == obj]
    score_sum = sum(c['score'] for c in subset)
    theory = {c['platform']: objective_alloc[obj] * c['score'] / score_sum for c in subset}
    alloc = largest_remainder(theory, objective_alloc[obj])
    for c in subset:
        p = c['platform']
        cell_theory[(p, obj)] = theory[p]
        cell_alloc[(p, obj)] = alloc[p]
        cell_score_share[(p, obj)] = c['score'] / score_sum

for c in CELLS:
    key = (c['platform'], c['objective'])
    c['score_share'] = cell_score_share[key]
    c['theory_alloc'] = cell_theory[key]
    c['alloc'] = cell_alloc[key]
    c['rounding_delta'] = c['alloc'] - c['theory_alloc']
    c['budget_share'] = c['alloc'] / BASE_BUDGET
    c['expected_outcome'] = c['alloc'] / c['predicted_cpa']
    c['unit_value'] = OBJECTIVES[c['objective']]['unit_value']
    c['expected_gmv'] = c['expected_outcome'] * c['unit_value']
    c['expected_roi'] = c['expected_gmv'] / c['alloc']

platform_totals = {p: sum(c['alloc'] for c in CELLS if c['platform'] == p) for p in PLATFORMS}
platform_headroom = {p: PLATFORM_DATA[p]['monthly_cap'] - platform_totals[p] for p in PLATFORMS}
platform_utilization = {p: platform_totals[p] / PLATFORM_DATA[p]['monthly_cap'] for p in PLATFORMS}
assert all(v >= 0 for v in platform_headroom.values())
assert sum(platform_totals.values()) == BASE_BUDGET

objective_outcome = {
    o: sum(c['expected_outcome'] for c in CELLS if c['objective'] == o) for o in OBJECTIVE_ORDER
}
objective_gmv = {
    o: sum(c['expected_gmv'] for c in CELLS if c['objective'] == o) for o in OBJECTIVE_ORDER
}
objective_attainment = {o: objective_outcome[o] / OBJECTIVES[o]['target'] for o in OBJECTIVE_ORDER}
objective_weighted_cpa = {o: objective_alloc[o] / objective_outcome[o] for o in OBJECTIVE_ORDER}
base_expected_gmv = sum(objective_gmv.values())
base_expected_roi = base_expected_gmv / BASE_BUDGET
base_gmv_gap = AD_GMV_TARGET - base_expected_gmv

# 机动金。
for pool in RESERVE_POOLS:
    pool['amount'] = int(round(RESERVE_AMOUNT * pool['share']))
    pool['expected_gmv'] = pool['amount'] * pool['marginal_roi']
# 比例乘积在此场景均整数；仍做尾差防护，差额并入效果加码池。
pool_diff = RESERVE_AMOUNT - sum(p['amount'] for p in RESERVE_POOLS)
if pool_diff:
    RESERVE_POOLS[0]['amount'] += pool_diff
    RESERVE_POOLS[0]['expected_gmv'] = RESERVE_POOLS[0]['amount'] * RESERVE_POOLS[0]['marginal_roi']
reserve_expected_gmv = sum(p['expected_gmv'] for p in RESERVE_POOLS)
reserve_week_amount = [int(round(RESERVE_AMOUNT * r)) for r in RESERVE_WEEK_AUTH]
reserve_diff = RESERVE_AMOUNT - sum(reserve_week_amount)
if reserve_diff:
    reserve_week_amount[-1] += reserve_diff
reserve_cum_amount = [sum(reserve_week_amount[:i + 1]) for i in range(4)]
reserve_cum_ratio = [sum(RESERVE_WEEK_AUTH[:i + 1]) for i in range(4)]
full_expected_gmv = base_expected_gmv + reserve_expected_gmv
full_expected_roi = full_expected_gmv / TOTAL_BUDGET

# 周度节奏：先按目标周权重确定行边际，再把每个目标内平台预算按行列边际取整。
objective_week_budget = {}
weekly_cell_budget = {}
for obj in OBJECTIVE_ORDER:
    weights = OBJECTIVES[obj]['weekly']
    assert abs(sum(weights) - 1.0) < 1e-9
    row_totals = largest_remainder_list([objective_alloc[obj] * w for w in weights], objective_alloc[obj])
    objective_week_budget[obj] = row_totals
    cols = [cell_alloc[(p, obj)] for p in PLATFORMS]
    continuous = [[cell_alloc[(p, obj)] * weights[wi] for p in PLATFORMS] for wi in range(4)]
    rounded = round_matrix_to_margins(continuous, row_totals, cols)
    weekly_cell_budget[obj] = {
        WEEKS[wi]['code']: {PLATFORMS[j]: rounded[wi][j] for j in range(len(PLATFORMS))}
        for wi in range(4)
    }
    for wi in range(4):
        assert sum(rounded[wi]) == row_totals[wi]
    for j, p in enumerate(PLATFORMS):
        assert sum(rounded[wi][j] for wi in range(4)) == cell_alloc[(p, obj)]

week_base_totals = [sum(objective_week_budget[o][wi] for o in OBJECTIVE_ORDER) for wi in range(4)]
assert sum(week_base_totals) == BASE_BUDGET
week_base_cum = [sum(week_base_totals[:i + 1]) for i in range(4)]
week_full_cash = [week_base_totals[i] + reserve_week_amount[i] for i in range(4)]
week_full_cum = [sum(week_full_cash[:i + 1]) for i in range(4)]
platform_week_budget = {
    p: [sum(weekly_cell_budget[o][WEEKS[wi]['code']][p] for o in OBJECTIVE_ORDER) for wi in range(4)]
    for p in PLATFORMS
}
for p in PLATFORMS:
    assert sum(platform_week_budget[p]) == platform_totals[p]

# 预警线。
weekly_alert_lines = []
for i, w in enumerate(WEEKS):
    weekly_alert_lines.append(dict(
        week=w['code'], period=w['period'], base_cap=week_base_totals[i],
        yellow=week_base_totals[i] * 0.90, red=week_base_totals[i] * 1.00,
        freeze=week_base_totals[i] * 1.10,
        cum_base=week_base_cum[i], cum_yellow=week_base_cum[i] * 1.03,
        cum_red=week_base_cum[i] * 1.05, cum_freeze=week_base_cum[i] * 1.08,
    ))
cpa_alert = {
    o: dict(target=OBJECTIVES[o]['cost_cap'],
            yellow=OBJECTIVES[o]['cost_cap'] * 1.15,
            red=OBJECTIVES[o]['cost_cap'] * 1.30,
            min_spend=OBJECTIVES[o]['min_eval_spend'])
    for o in OBJECTIVE_ORDER
}

# ============================================================
# 3) 附件生成
# ============================================================
def add_table_sheet(wb, sheet_name, title, headers, rows, widths, first=False):
    if first:
        ws = wb.active
        ws.title = sheet_name
    else:
        ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


def generate_attachments():
    # ---------- 附件01 月度经营目标与预算约束 ----------
    wb = Workbook()
    add_table_sheet(
        wb, '经营目标与约束', f'{BRAND} 2026年4月经营目标与预算约束（编制基准日{BASE_DATE_STR}）',
        ['项目', '数值', '单位', '口径说明'], [
            ['预算月份', BUDGET_MONTH, '月', '本次编制对象为2026年4月自然月'],
            ['编制基准日', BASE_DATE_STR, '日期', '预算审批与数据冻结日期'],
            ['月度全店GMV目标', TOTAL_GMV_TARGET, 'CNY', '全渠道经营口径，不限广告归因'],
            ['广告归因GMV目标', AD_GMV_TARGET, 'CNY', '30日点击归因+站内闭环归因合并去重'],
            ['广告归因GMV占比', AD_GMV_TARGET / TOTAL_GMV_TARGET, '比例', '广告归因GMV目标/全店GMV目标'],
            ['目标混合ROI', TARGET_BLENDED_ROI, '倍', '广告归因GMV目标/广告预算总盘'],
            ['3月实际广告消耗', MARCH_ACTUAL_SPEND, 'CNY', '财务已入账口径'],
            ['3月实际广告ROI', MARCH_ACTUAL_ROI, '倍', '3月广告归因GMV/3月实际广告消耗'],
            ['现金预算上限', CASH_CAP, 'CNY', '4月营销现金池可支付上限'],
            ['环比增长上限', MAX_MOM_GROWTH, '比例', '4月预算不得高于3月实际消耗×(1+35%)'],
            ['机动金比例', RESERVE_RATIO, '比例', '月度广告预算总盘中锁定为机动金的比例'],
        ], [22, 18, 12, 72], first=True)
    for row in range(3, 12):
        if wb['经营目标与约束'].cell(row=row, column=1).value in ('广告归因GMV占比', '环比增长上限', '机动金比例'):
            wb['经营目标与约束'].cell(row=row, column=2).number_format = '0.0%'
        elif row >= 5:
            wb['经营目标与约束'].cell(row=row, column=2).number_format = '#,##0.00'
    add_table_sheet(
        wb, '目标需求参数', f'{BRAND} 2026年4月多目标需求参数',
        ['目标', '目标成果量', '成果单位', '最高可承受CPA(CNY)', '战略系数', '单位成果价值(CNY)', '单位成果价值口径', '周度节奏权重'],
        [[o, OBJECTIVES[o]['target'], OBJECTIVES[o]['unit'], OBJECTIVES[o]['cost_cap'],
          OBJECTIVES[o]['strategic'], round(OBJECTIVES[o]['unit_value'], 2), OBJECTIVES[o]['note'],
          '/'.join(f"{WEEKS[i]['code']}={OBJECTIVES[o]['weekly'][i]:.0%}" for i in range(4))]
         for o in OBJECTIVE_ORDER],
        [12, 14, 14, 20, 12, 18, 72, 46])
    add_table_sheet(
        wb, '预算编制边界', f'{BRAND} 预算编制边界与审批前提',
        ['边界项', '内容', '审批含义'], [
            ['预算币种', '人民币CNY', '全部预算、CPA、GMV均按人民币口径'],
            ['目标边界', '拉新/复购/清库存三类效果目标', '品牌曝光、达人内容制作费、平台服务费不进入本题预算盘子'],
            ['平台边界', '抖音、快手、小红书、淘宝直通车、京东快车', '不得新增未在附件02登记的平台'],
            ['库存边界', '附件03六个SKU目标清货18,000件', '清库存预算不得推动低于毛利底线的售价'],
            ['审批边界', f'{COMPANY}品牌营销中心+财务BP联合审批', '跨目标调整超过常规盘5%须重新审批'],
        ], [18, 72, 72])
    wb.save(os.path.join(ATT, '附件01_月度经营目标与预算约束.xlsx'))

    # ---------- 附件02 平台目标效率基准 ----------
    wb = Workbook()
    eff_rows = []
    for platform, objective, march_cpa, pred_cpa, fit, near28_spend, near28_outcome, note in CELL_INPUT:
        eff_rows.append([platform, objective, march_cpa, pred_cpa, fit,
                         OBJECTIVES[objective]['cost_cap'], near28_spend, near28_outcome, note])
    add_table_sheet(
        wb, '平台目标效率', f'{BRAND} 平台×目标效率基准（3月实测+4月预测）',
        ['平台', '目标', '3月实测CPA(CNY)', '4月预测CPA(CNY)', '目标适配系数', '目标CPA上限(CNY)', '近28天消耗(CNY)', '近28天成果量', '效率依据'],
        eff_rows, [14, 10, 16, 16, 14, 16, 16, 14, 70], first=True)
    cap_rows = []
    for p in PLATFORMS:
        d = PLATFORM_DATA[p]
        cap_rows.append([p, d['monthly_cap'], d['min_budget'], d['role'], d['risk']])
    add_table_sheet(
        wb, '平台容量与边界', f'{BRAND} 平台月度容量与角色边界',
        ['平台', '月消耗容量上限(CNY)', '最低有效消耗门槛(CNY)', '平台角色定位', '主要风险'],
        cap_rows, [14, 20, 20, 44, 66])
    wb.save(os.path.join(ATT, '附件02_平台目标效率基准.xlsx'))

    # ---------- 附件03 清库存货盘与毛利底线 ----------
    wb = Workbook()
    inv_rows = []
    for r in INVENTORY:
        max_ad_cost = r['asp'] * 0.30
        inv_rows.append([r['sku'], r['name'], r['stock'], r['target'], r['asp'], r['cost'],
                         r['asp'] - r['cost'], max_ad_cost, r['weekly_natural'], r['reason']])
    inv_rows.append(['合计', '—', sum(r['stock'] for r in INVENTORY), inventory_target_units,
                     round(inventory_weighted_asp, 2), '—', round(inventory_margin_per_unit, 2),
                     round(sum(r['target'] * r['asp'] * 0.30 for r in INVENTORY) / inventory_target_units, 2),
                     sum(r['weekly_natural'] for r in INVENTORY), '加权ASP/毛利按目标清货量加权'])
    add_table_sheet(
        wb, '清库存货盘', f'{BRAND} 2026年4月清库存货盘（目标{inventory_target_units:,}件）',
        ['SKU', '商品', '期初库存(件)', '4月目标清货(件)', '清货ASP(CNY)', '单位成本(CNY)', '单位毛利(CNY)', '最高可承受单位广告费(CNY)', '周自然销量(件/周)', '清理原因'],
        inv_rows, [16, 30, 14, 16, 14, 14, 14, 22, 16, 58], first=True)
    add_table_sheet(
        wb, '毛利底线', f'{BRAND} 清库存毛利底线与投放约束',
        ['规则项', '数值/口径', '说明'], [
            ['目标清货总量', inventory_target_units, '六个SKU合计'],
            ['目标清货加权ASP', round(inventory_weighted_asp, 2), '目标清货GMV/目标清货件数；作为清库存单位成果价值'],
            ['目标清货单位毛利', round(inventory_margin_per_unit, 2), '目标清货毛利额/目标清货件数，不含广告费'],
            ['清库存CPA上限', OBJECTIVES['清库存']['cost_cap'], '实际单位广告费不得高于17元；黄色线+15%、红色线+30%'],
            ['最高可承受单位广告费', 'ASP×30%', '任何SKU实际广告费不得超过该SKU ASP×30%'],
            ['价格红线', '券后价不得低于单位成本+物流履约成本', '广告预算不得补贴到负毛利订单'],
        ], [24, 28, 80])
    wb.save(os.path.join(ATT, '附件03_清库存货盘与毛利底线.xlsx'))

    # ---------- 附件04 周度节奏与投放事件日历 ----------
    wb = Workbook()
    weekly_rows = []
    for o in OBJECTIVE_ORDER:
        weekly_rows.append([o] + OBJECTIVES[o]['weekly'] + [sum(OBJECTIVES[o]['weekly']), OBJECTIVES[o]['note']])
    add_table_sheet(
        wb, '周度节奏系数', f'{BRAND} 2026年4月分目标周度节奏系数',
        ['目标', 'W1 4/1-4/7', 'W2 4/8-4/14', 'W3 4/15-4/21', 'W4 4/22-4/30', '合计', '节奏依据'],
        weekly_rows, [12, 14, 14, 14, 14, 10, 76], first=True)
    add_table_sheet(
        wb, '事件日历', f'{BRAND} 2026年4月投放事件日历',
        ['日期窗口', '事件', '流量/转化影响', '预算动作'], [list(x) for x in EVENTS],
        [24, 18, 24, 76])
    auth_rows = []
    for i, w in enumerate(WEEKS):
        auth_rows.append([w['code'], w['period'], RESERVE_WEEK_AUTH[i],
                          '不允许自动释放' if i == 0 else '周度复盘后可按触发条件释放',
                          'W1锁定；W2起按效果/库存/风险证据释放'])
    add_table_sheet(
        wb, '机动金授权窗口', f'{BRAND} 机动金周度授权窗口',
        ['周次', '日期窗口', '当周授权比例', '授权性质', '口径说明'], auth_rows,
        [10, 26, 14, 30, 66])
    wb.save(os.path.join(ATT, '附件04_周度节奏与投放事件日历.xlsx'))

    # ---------- 附件05 预算编制规则与预警口径 ----------
    wb = Workbook()
    rules = [
        ['BA-01', '预算总盘', '预算总盘=min(现金预算上限, 3月实际消耗×(1+35%), 广告归因GMV目标/目标混合ROI)', '必须指出 binding constraint，不得只用现金上限'],
        ['BA-02', '机动金预留', '机动金=预算总盘×12%，常规投放盘=预算总盘-机动金', '机动金不进入平台×目标初始分配矩阵'],
        ['BA-03', '目标需求权重', '目标需求金额=目标成果量×最高可承受CPA×战略系数；常规盘按需求金额权重归一化', '不得直接按历史消耗占比拍脑袋分配'],
        ['BA-04', '平台×目标打分', '综合得分=(目标CPA上限/4月预测CPA)×目标适配系数；目标内按得分占比分配', '效率与适配必须同时入模'],
        ['BA-05', '容量与边界', '平台合计不得超过附件02月消耗容量上限，也不得低于最低有效消耗门槛', '容量校验必须逐平台通过'],
        ['BA-06', '周度拨付', '常规盘按附件04分目标周度系数拨付；行/列取整后合计必须零差异', '清库存后置、复购月末抬升、拉新前中段保持'],
        ['BA-07', '机动金授权', '机动金按效果加码48%/清库存冲刺32%/风险修复20%分池；W1授权0%、W2授权20%、W3授权35%、W4授权45%；授权不等于消耗', '只有触发条件成立并经审批才可动用'],
        ['BA-08', '超支预警', '周消耗达到周常规盘90%触发黄色复核；无机动金审批达到100%触发红色冻结新增计划；达到110%强制停投', '同时按累计消耗偏离+3%/+5%/+8%执行黄色/红色/停投复核'],
        ['BA-09', '效率止损', '实际CPA高于目标CPA上限15%为黄色、高于30%为红色；未达最低判断消耗不得过早关停', '最低判断消耗：拉新12,000、复购8,000、清库存6,000'],
        ['BA-10', '复算审计', '矩阵、平台、目标、周度、机动金池、授权窗口全部勾稽零差异；交付物保留公式与血缘', '任何手工覆盖公式均视为不可审计'],
    ]
    add_table_sheet(
        wb, 'BA规则', f'{BRAND} 广告预算编制规则BA-01~10',
        ['规则编号', '规则主题', '规则口径', '审计要求'], rules,
        [10, 18, 86, 58], first=True)
    alert_rows = [
        ['周消耗黄色线', '周常规盘×90%', '投放运营当日复核消耗预测与剩余素材量'],
        ['周消耗红色线', '周常规盘×100%', '无已审批机动金不得新增计划或提高出价'],
        ['周消耗冻结线', '周常规盘×110%', '强制停投并由投放负责人审批恢复'],
        ['累计偏离黄色线', '累计常规盘×103%', '财务BP复核是否需要跨周调剂'],
        ['累计偏离红色线', '累计常规盘×105%', '冻结低效单元并提交调整单'],
        ['累计偏离冻结线', '累计常规盘×108%', '暂停非必要加投，等待月度预算委员会复核'],
        ['CPA黄色线', '目标CPA上限×115%', '达到最低判断消耗后触发素材/定向/出价复核'],
        ['CPA红色线', '目标CPA上限×130%', '暂停扩量并回收剩余预算至同目标池'],
    ]
    add_table_sheet(
        wb, '预警阈值', f'{BRAND} 超支与效率预警阈值',
        ['预警项', '阈值口径', '动作要求'], alert_rows, [22, 30, 78])
    pool_rows = [[p['name'], p['share'], p['marginal_roi'], p['trigger'], p['owner'], p['unused']]
                 for p in RESERVE_POOLS]
    add_table_sheet(
        wb, '机动金池参数', f'{BRAND} 机动金分池比例与边际ROI假设',
        ['机动金池', '比例', '边际ROI假设', '触发条件', '审批人', '未触发处理'],
        pool_rows, [18, 10, 14, 82, 34, 34])
    approve_rows = [
        ['目标内平台调剂', '单次不超过该目标预算5%', '广告投放经理审批，次日同步财务BP'],
        ['跨目标调剂', '任意金额', '品牌营销中心投放负责人+财务BP双审'],
        ['机动金-效果加码池', '单次不超过40,000元', '广告投放经理+财务BP双审'],
        ['机动金-清库存冲刺池', '单次不超过35,000元', '广告投放经理+商品运营负责人双审'],
        ['机动金-风险修复池', '单次不超过25,000元', '品牌营销中心投放负责人审批'],
        ['超预算消耗恢复', '任意金额', '必须提交原因、证据、回收路径后重新审批'],
    ]
    add_table_sheet(
        wb, '审批与调整权限', f'{BRAND} 预算调整审批权限',
        ['调整类型', '额度边界', '审批要求'], approve_rows, [26, 30, 72])
    wb.save(os.path.join(ATT, '附件05_预算编制规则与预警口径.xlsx'))


# ============================================================
# 4) 交付物生成（真实公式 + OOXML 缓存值）
# ============================================================
FORMULA_CACHE = {}
CNY = '#,##0'
CNY2 = '#,##0.00'
PCT1 = '0.0%'
PCT2 = '0.00%'
NUM2 = '0.00'
NUM4 = '0.0000'


def put(ws, r, c, v, fmt=None):
    cell = ws.cell(row=r, column=c)
    if isinstance(v, tuple) and isinstance(v[0], str) and v[0].startswith('='):
        cell.value = v[0]
        FORMULA_CACHE.setdefault(ws.title, {})[f'{get_column_letter(c)}{r}'] = v[1]
    else:
        cell.value = v
    if fmt:
        cell.number_format = fmt


def put_row(ws, r, vals, fmts=None):
    for i, v in enumerate(vals, 1):
        put(ws, r, i, v, (fmts or {}).get(i))


def sheet_ref(name):
    return "'" + name.replace("'", "''") + "'"


def formula_note(ws, row, ncol):
    ws.cell(row=row, column=1, value='公式说明').font = SECT_FONT
    ws.cell(row=row, column=2, value='带公式单元格均由gen_data.py写入OOXML缓存值，可用Excel或openpyxl data_only回读复核。')
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=ncol)


def generate_deliverable():
    global FORMULA_CACHE
    FORMULA_CACHE = {}
    wb = Workbook()
    wb.remove(wb.active)
    ws_sum = wb.create_sheet('执行摘要与审批结论')
    ws_obj = wb.create_sheet('目标需求与权重')
    ws_mat = wb.create_sheet('平台目标分配矩阵')
    ws_cap = wb.create_sheet('平台容量校验')
    ws_res = wb.create_sheet('机动金与释放预案')
    ws_week = wb.create_sheet('周度拨付节奏')
    ws_alert = wb.create_sheet('超支预警线')
    ws_audit = wb.create_sheet('复算勾稽与血缘')

    mat_name = sheet_ref(ws_mat.title)
    obj_name = sheet_ref(ws_obj.title)
    cap_name = sheet_ref(ws_cap.title)
    res_name = sheet_ref(ws_res.title)
    week_name = sheet_ref(ws_week.title)

    # ---------- Sheet2 目标需求与权重 ----------
    write_title(ws_obj, f'{BRAND} 2026年4月目标需求反推与常规盘分配（BA-03）', 11)
    h_obj = ['目标', '目标成果量', '成果单位', '最高可承受CPA(CNY)', '战略系数', '需求金额(CNY)',
             '需求权重', '常规盘分配(CNY)', '加权预测CPA(CNY)', '预测成果量', '目标达成率']
    ws_obj.append(h_obj)
    style_header(ws_obj, 2, len(h_obj))
    obj_row = {}
    for idx, obj in enumerate(OBJECTIVE_ORDER, 3):
        obj_row[obj] = idx
        o = OBJECTIVES[obj]
        demand = objective_demand[obj]
        weight = objective_weight[obj]
        alloc = objective_alloc[obj]
        out = objective_outcome[obj]
        put_row(ws_obj, idx, [
            obj, o['target'], o['unit'], o['cost_cap'], o['strategic'],
            (f'=B{idx}*D{idx}*E{idx}', demand),
            (f'=F{idx}/SUM($F$3:$F$5)', weight),
            alloc,
            (f'=H{idx}/J{idx}', objective_weighted_cpa[obj]),
            (f'=SUMIF({mat_name}!$B$3:$B$17,A{idx},{mat_name}!$L$3:$L$17)', out),
            (f'=J{idx}/B{idx}', objective_attainment[obj]),
        ], {2: '#,##0', 4: CNY2, 5: '0.00', 6: CNY2, 7: PCT2, 8: CNY,
            9: CNY2, 10: '#,##0.0', 11: PCT1})
    put_row(ws_obj, 7, [
        '合计', '', '', '', '',
        ('=SUM(F3:F5)', total_objective_demand),
        ('=SUM(G3:G5)', 1.0),
        ('=SUM(H3:H5)', BASE_BUDGET), '',
        ('=SUM(J3:J5)', sum(objective_outcome.values())), ''
    ], {6: CNY2, 7: PCT2, 8: CNY, 10: '#,##0.0'})
    ws_obj.cell(row=9, column=1, value='口径说明').font = SECT_FONT
    ws_obj.cell(row=9, column=2, value='需求金额=目标成果量×最高可承受CPA×战略系数；常规盘分配按需求权重归一化并用最大余数法取整，H列合计严格等于常规投放盘。')
    ws_obj.merge_cells(start_row=9, start_column=2, end_row=9, end_column=11)
    autowidth(ws_obj, [12, 14, 14, 18, 12, 16, 12, 16, 16, 14, 12])
    wrap_all(ws_obj, min_row=2)
    ws_obj.freeze_panes = 'A3'

    # ---------- Sheet3 平台目标分配矩阵 ----------
    write_title(ws_mat, f'{BRAND} 平台×目标预算分配矩阵（常规盘{BASE_BUDGET:,}元）', 15)
    h_mat = ['平台', '目标', '预测CPA(CNY)', '适配系数', '效率指数', '综合得分', '目标内得分占比',
             '理论分配(CNY)', '最终分配(CNY)', '取整调整(CNY)', '常规盘占比', '预测成果量',
             '单位成果价值(CNY)', '预测GMV(CNY)', '预测ROI']
    ws_mat.append(h_mat)
    style_header(ws_mat, 2, len(h_mat))
    for idx, c in enumerate(CELLS, 3):
        orow = obj_row[c['objective']]
        put_row(ws_mat, idx, [
            c['platform'], c['objective'], c['predicted_cpa'], c['fit'],
            (f'={obj_name}!$D${orow}/C{idx}', c['efficiency']),
            (f'=E{idx}*D{idx}', c['score']),
            (f'=F{idx}/SUMIF($B$3:$B$17,B{idx},$F$3:$F$17)', c['score_share']),
            (f'=ROUND(SUMIF({obj_name}!$A$3:$A$5,B{idx},{obj_name}!$H$3:$H$5)*G{idx},2)', c['theory_alloc']),
            c['alloc'],
            (f'=I{idx}-H{idx}', c['rounding_delta']),
            (f'=I{idx}/SUM($I$3:$I$17)', c['budget_share']),
            (f'=I{idx}/C{idx}', c['expected_outcome']),
            c['unit_value'],
            (f'=L{idx}*M{idx}', c['expected_gmv']),
            (f'=N{idx}/I{idx}', c['expected_roi']),
        ], {3: CNY2, 4: '0.00', 5: NUM4, 6: NUM4, 7: PCT2, 8: CNY2, 9: CNY,
            10: CNY2, 11: PCT2, 12: '#,##0.0', 13: CNY2, 14: CNY, 15: '0.00'})
    autowidth(ws_mat, [14, 10, 14, 10, 12, 12, 14, 15, 15, 13, 12, 14, 17, 15, 10])
    wrap_all(ws_mat, min_row=2)
    ws_mat.freeze_panes = 'A3'

    pivot_title_row = 20
    ws_mat.cell(row=pivot_title_row, column=1, value='平台×目标最终分配矩阵（CNY）').font = SECT_FONT
    ws_mat.merge_cells(start_row=pivot_title_row, start_column=1, end_row=pivot_title_row, end_column=8)
    pivot_header_row = 21
    pivot_headers = ['目标'] + PLATFORMS + ['合计', '占常规盘']
    for c, h in enumerate(pivot_headers, 1):
        put(ws_mat, pivot_header_row, c, h)
    style_header(ws_mat, pivot_header_row, len(pivot_headers))
    for ridx, obj in enumerate(OBJECTIVE_ORDER, 22):
        vals = [obj]
        for cidx, platform in enumerate(PLATFORMS, 2):
            expected = cell_alloc[(platform, obj)]
            vals.append((f'=SUMIFS($I$3:$I$17,$B$3:$B$17,$A{ridx},$A$3:$A$17,{get_column_letter(cidx)}${pivot_header_row})',
                         expected))
        vals += [
            (f'=SUM(B{ridx}:F{ridx})', objective_alloc[obj]),
            (f'=G{ridx}/$G$25', objective_alloc[obj] / BASE_BUDGET),
        ]
        put_row(ws_mat, ridx, vals, {2: CNY, 3: CNY, 4: CNY, 5: CNY, 6: CNY, 7: CNY, 8: PCT1})
    total_vals = ['平台合计']
    for cidx, platform in enumerate(PLATFORMS, 2):
        total_vals.append((f'=SUM({get_column_letter(cidx)}22:{get_column_letter(cidx)}24)', platform_totals[platform]))
    total_vals += [('=SUM(G22:G24)', BASE_BUDGET), ('=SUM(H22:H24)', 1.0)]
    put_row(ws_mat, 25, total_vals, {2: CNY, 3: CNY, 4: CNY, 5: CNY, 6: CNY, 7: CNY, 8: PCT1})
    formula_note(ws_mat, 27, 15)

    # ---------- Sheet4 平台容量校验 ----------
    write_title(ws_cap, f'{BRAND} 平台月度容量校验（BA-05）', 9)
    h_cap = ['平台', '常规盘分配(CNY)', '月容量上限(CNY)', '容量余量(CNY)', '容量利用率',
             '最低有效消耗门槛(CNY)', '容量校验', '平台角色定位', '主要风险']
    ws_cap.append(h_cap)
    style_header(ws_cap, 2, len(h_cap))
    for idx, p in enumerate(PLATFORMS, 3):
        d = PLATFORM_DATA[p]
        total = platform_totals[p]
        put_row(ws_cap, idx, [
            p,
            (f'=SUMIF({mat_name}!$A$3:$A$17,A{idx},{mat_name}!$I$3:$I$17)', total),
            d['monthly_cap'],
            (f'=C{idx}-B{idx}', platform_headroom[p]),
            (f'=B{idx}/C{idx}', platform_utilization[p]),
            d['min_budget'],
            (f'=IF(AND(B{idx}<=C{idx},B{idx}>=F{idx}),"通过","不通过")', '通过' if d['min_budget'] <= total <= d['monthly_cap'] else '不通过'),
            d['role'], d['risk']
        ], {2: CNY, 3: CNY, 4: CNY, 5: PCT1, 6: CNY})
    put_row(ws_cap, 9, [
        '合计', ('=SUM(B3:B7)', BASE_BUDGET), ('=SUM(C3:C7)', sum(PLATFORM_DATA[p]['monthly_cap'] for p in PLATFORMS)),
        ('=SUM(D3:D7)', sum(platform_headroom.values())), ('=B9/C9', BASE_BUDGET / sum(PLATFORM_DATA[p]['monthly_cap'] for p in PLATFORMS)),
        ('=SUM(F3:F7)', sum(PLATFORM_DATA[p]['min_budget'] for p in PLATFORMS)),
        (f'=COUNTIF(G3:G7,"通过")', len(PLATFORMS)), '', ''
    ], {2: CNY, 3: CNY, 4: CNY, 5: PCT1, 6: CNY, 7: '0'})
    autowidth(ws_cap, [14, 17, 17, 15, 12, 20, 10, 44, 64])
    wrap_all(ws_cap, min_row=2)
    ws_cap.freeze_panes = 'A3'

    # ---------- Sheet5 机动金与释放预案 ----------
    write_title(ws_res, f'{BRAND} 机动金预留与释放预案（总盘{TOTAL_BUDGET:,}元×{RESERVE_RATIO:.0%}）', 8)
    h_res = ['机动金池', '比例', '金额(CNY)', '触发条件', '审批人', '边际ROI假设', '预计GMV(CNY)', '未触发处理']
    ws_res.append(h_res)
    style_header(ws_res, 2, len(h_res))
    for idx, pool in enumerate(RESERVE_POOLS, 3):
        put_row(ws_res, idx, [
            pool['name'], pool['share'],
            (f'=ROUND($B$11*B{idx},0)', pool['amount']),
            pool['trigger'], pool['owner'], pool['marginal_roi'],
            (f'=C{idx}*F{idx}', pool['expected_gmv']), pool['unused']
        ], {2: PCT1, 3: CNY, 6: '0.00', 7: CNY})
    put_row(ws_res, 6, ['合计', ('=SUM(B3:B5)', 1.0), ('=SUM(C3:C5)', RESERVE_AMOUNT), '', '', '',
                        ('=SUM(G3:G5)', reserve_expected_gmv), ''], {2: PCT1, 3: CNY, 7: CNY})
    put_row(ws_res, 9, ['月度广告预算总盘', TOTAL_BUDGET], {2: CNY})
    put_row(ws_res, 10, ['机动金比例', RESERVE_RATIO], {2: PCT1})
    put_row(ws_res, 11, ['机动金总额', ('=ROUND(B9*B10,0)', RESERVE_AMOUNT)], {2: CNY})
    put_row(ws_res, 12, ['常规投放盘', ('=B9-B11', BASE_BUDGET)], {2: CNY})

    ws_res.cell(row=14, column=1, value='周度授权窗口（授权不等于消耗）').font = SECT_FONT
    h_auth = ['周次', '日期窗口', '当周授权比例', '当周授权额度(CNY)', '累计比例', '累计授权额度(CNY)', '释放门槛']
    for c, h in enumerate(h_auth, 1):
        put(ws_res, 15, c, h)
    style_header(ws_res, 15, len(h_auth))
    for i, w in enumerate(WEEKS):
        r = 16 + i
        gate = '锁定，不允许自动释放' if i == 0 else '周度复盘后，效果/库存/风险任一触发条件成立且完成审批'
        put_row(ws_res, r, [
            w['code'], w['period'], RESERVE_WEEK_AUTH[i],
            (f'=ROUND($B$11*C{r},0)', reserve_week_amount[i]),
            (f'=SUM($C$16:C{r})', reserve_cum_ratio[i]),
            (f'=SUM($D$16:D{r})', reserve_cum_amount[i]), gate
        ], {3: PCT1, 4: CNY, 5: PCT1, 6: CNY})
    put_row(ws_res, 20, ['合计', '', ('=SUM(C16:C19)', sum(RESERVE_WEEK_AUTH)),
                         ('=SUM(D16:D19)', RESERVE_AMOUNT), '', '', ''], {3: PCT1, 4: CNY})
    autowidth(ws_res, [18, 12, 16, 74, 32, 13, 16, 30])
    wrap_all(ws_res, min_row=2)
    ws_res.freeze_panes = 'A3'

    # ---------- Sheet6 周度拨付节奏 ----------
    write_title(ws_week, f'{BRAND} 2026年4月周度拨付节奏（常规盘+机动金授权）', 9)
    h_week = ['目标/汇总'] + [w['short'] for w in WEEKS] + ['合计', '月度分配', '差异', '节奏说明']
    ws_week.append(h_week)
    style_header(ws_week, 2, len(h_week))
    for ridx, obj in enumerate(OBJECTIVE_ORDER, 3):
        vals = [obj] + objective_week_budget[obj]
        vals += [
            (f'=SUM(B{ridx}:E{ridx})', objective_alloc[obj]),
            (f'={obj_name}!H{obj_row[obj]}', objective_alloc[obj]),
            (f'=F{ridx}-G{ridx}', 0),
            OBJECTIVES[obj]['note'],
        ]
        put_row(ws_week, ridx, vals, {2: CNY, 3: CNY, 4: CNY, 5: CNY, 6: CNY, 7: CNY, 8: CNY})
    row = 7
    vals = ['常规盘周合计']
    for wi in range(4):
        col = get_column_letter(2 + wi)
        vals.append((f'=SUM({col}3:{col}5)', week_base_totals[wi]))
    vals += [('=SUM(B7:E7)', BASE_BUDGET), ('=SUM(G3:G5)', BASE_BUDGET), ('=F7-G7', 0), '分目标节奏汇总']
    put_row(ws_week, row, vals, {2: CNY, 3: CNY, 4: CNY, 5: CNY, 6: CNY, 7: CNY, 8: CNY})
    vals = ['累计常规盘']
    for wi in range(4):
        col = get_column_letter(2 + wi)
        if wi == 0:
            vals.append((f'={col}7', week_base_cum[wi]))
        else:
            prev = get_column_letter(1 + wi)
            vals.append((f'={prev}8+{col}7', week_base_cum[wi]))
    vals += ['', '', '', '累计常规拨付线']
    put_row(ws_week, 8, vals, {2: CNY, 3: CNY, 4: CNY, 5: CNY})
    vals = ['机动金当周授权']
    for wi in range(4):
        col = get_column_letter(2 + wi)
        vals.append((f'={res_name}!{get_column_letter(4)}{16 + wi}', reserve_week_amount[wi]))
    vals += [('=SUM(B9:E9)', RESERVE_AMOUNT), '', '', '授权额度，不等于计划消耗']
    put_row(ws_week, 9, vals, {2: CNY, 3: CNY, 4: CNY, 5: CNY, 6: CNY})
    vals = ['含机动金可拨付上限']
    for wi in range(4):
        col = get_column_letter(2 + wi)
        vals.append((f'={col}7+{col}9', week_full_cash[wi]))
    vals += [('=SUM(B10:E10)', TOTAL_BUDGET), '', '', '若全部触发并获批后的现金拨付上限']
    put_row(ws_week, 10, vals, {2: CNY, 3: CNY, 4: CNY, 5: CNY, 6: CNY})
    vals = ['累计含机动金上限']
    for wi in range(4):
        col = get_column_letter(2 + wi)
        if wi == 0:
            vals.append((f'={col}10', week_full_cum[wi]))
        else:
            prev = get_column_letter(1 + wi)
            vals.append((f'={prev}11+{col}10', week_full_cum[wi]))
    vals += ['', '', '', '累计现金拨付上限']
    put_row(ws_week, 11, vals, {2: CNY, 3: CNY, 4: CNY, 5: CNY})

    ws_week.cell(row=13, column=1, value='平台×周拨付矩阵（CNY）').font = SECT_FONT
    h_pw = ['平台'] + [w['short'] for w in WEEKS] + ['合计', '月度平台分配', '差异']
    for c, h in enumerate(h_pw, 1):
        put(ws_week, 14, c, h)
    style_header(ws_week, 14, len(h_pw))
    for ridx, p in enumerate(PLATFORMS, 15):
        vals = [p] + platform_week_budget[p]
        vals += [
            (f'=SUM(B{ridx}:E{ridx})', platform_totals[p]),
            (f'={cap_name}!B{PLATFORMS.index(p) + 3}', platform_totals[p]),
            (f'=F{ridx}-G{ridx}', 0),
        ]
        put_row(ws_week, ridx, vals, {2: CNY, 3: CNY, 4: CNY, 5: CNY, 6: CNY, 7: CNY, 8: CNY})
    vals = ['平台周合计']
    for wi in range(4):
        col = get_column_letter(2 + wi)
        vals.append((f'=SUM({col}15:{col}19)', week_base_totals[wi]))
    vals += [('=SUM(B20:E20)', BASE_BUDGET), ('=SUM(G15:G19)', BASE_BUDGET), ('=F20-G20', 0)]
    put_row(ws_week, 20, vals, {2: CNY, 3: CNY, 4: CNY, 5: CNY, 6: CNY, 7: CNY, 8: CNY})
    autowidth(ws_week, [16, 15, 15, 15, 15, 15, 15, 12, 62])
    wrap_all(ws_week, min_row=2)
    ws_week.freeze_panes = 'B3'

    # ---------- Sheet7 超支预警线 ----------
    write_title(ws_alert, f'{BRAND} 周度超支预警线与CPA效率止损线（BA-08/09）', 10)
    h_alert = ['周次', '周常规盘(CNY)', '黄色线90%', '红色线100%', '冻结线110%',
               '累计常规盘(CNY)', '累计黄色+3%', '累计红色+5%', '累计冻结+8%', '动作口径']
    ws_alert.append(h_alert)
    style_header(ws_alert, 2, len(h_alert))
    for i, line in enumerate(weekly_alert_lines, 3):
        wi = i - 3
        wcol = get_column_letter(2 + wi)
        put_row(ws_alert, i, [
            WEEKS[wi]['code'] + ' ' + WEEKS[wi]['period'],
            (f'={week_name}!{wcol}7', line['base_cap']),
            (f'=B{i}*0.9', line['yellow']),
            (f'=B{i}*1.0', line['red']),
            (f'=B{i}*1.1', line['freeze']),
            (f'={week_name}!{wcol}8', line['cum_base']),
            (f'=F{i}*1.03', line['cum_yellow']),
            (f'=F{i}*1.05', line['cum_red']),
            (f'=F{i}*1.08', line['cum_freeze']),
            '黄色复核预测；红色无审批不得新增；冻结线强制停投'
        ], {2: CNY, 3: CNY2, 4: CNY, 5: CNY2, 6: CNY, 7: CNY2, 8: CNY2, 9: CNY2})

    ws_alert.cell(row=9, column=1, value='平台×周红色线（无审批机动金时的周消耗上限，CNY）').font = SECT_FONT
    h_pa = ['平台'] + [w['short'] for w in WEEKS] + ['月常规盘', '月冻结线110%', '动作']
    for c, h in enumerate(h_pa, 1):
        put(ws_alert, 10, c, h)
    style_header(ws_alert, 10, len(h_pa))
    for ridx, p in enumerate(PLATFORMS, 11):
        week_row_idx = 15 + PLATFORMS.index(p)
        vals = [p]
        for wi in range(4):
            col = get_column_letter(2 + wi)
            vals.append((f'={week_name}!{col}{week_row_idx}', platform_week_budget[p][wi]))
        vals += [
            (f'=SUM(B{ridx}:E{ridx})', platform_totals[p]),
            (f'=F{ridx}*1.1', platform_totals[p] * 1.1),
            '达到周红色线且无审批机动金时冻结新增计划'
        ]
        put_row(ws_alert, ridx, vals, {2: CNY, 3: CNY, 4: CNY, 5: CNY, 6: CNY, 7: CNY2})

    ws_alert.cell(row=18, column=1, value='CPA效率止损线').font = SECT_FONT
    h_cpa = ['目标', '目标CPA上限', '黄色线+15%', '红色线+30%', '最低判断消耗', '触发动作']
    for c, h in enumerate(h_cpa, 1):
        put(ws_alert, 19, c, h)
    style_header(ws_alert, 19, len(h_cpa))
    for ridx, obj in enumerate(OBJECTIVE_ORDER, 20):
        data = cpa_alert[obj]
        put_row(ws_alert, ridx, [
            obj, (f'={obj_name}!D{obj_row[obj]}', data['target']),
            (f'=B{ridx}*1.15', data['yellow']),
            (f'=B{ridx}*1.30', data['red']),
            data['min_spend'],
            '低于最低判断消耗不关停；达到黄色复核素材/定向/出价，达到红色暂停扩量并回收预算'
        ], {2: CNY2, 3: CNY2, 4: CNY2, 5: CNY})
    autowidth(ws_alert, [30, 16, 14, 14, 14, 17, 15, 15, 15, 72])
    wrap_all(ws_alert, min_row=2)
    ws_alert.freeze_panes = 'B3'

    # ---------- Sheet8 复算勾稽与血缘 ----------
    write_title(ws_audit, f'{BRAND} 预算方案复算勾稽与数据血缘（BA-10）', 6)
    h_audit = ['检查项', '左侧值', '右侧值', '差异', '公式/证据', '结论']
    ws_audit.append(h_audit)
    style_header(ws_audit, 2, len(h_audit))
    audit_rows = [
        ('矩阵最终分配合计=常规投放盘', (f'=SUM({mat_name}!I3:I17)', BASE_BUDGET), (f'=SUM({obj_name}!H3:H5)', BASE_BUDGET)),
        ('平台合计=常规投放盘', (f'=SUM({cap_name}!B3:B7)', BASE_BUDGET), (f'=SUM({obj_name}!H3:H5)', BASE_BUDGET)),
        ('周度节奏合计=常规投放盘', (f'={week_name}!F20', BASE_BUDGET), (f'=SUM({obj_name}!H3:H5)', BASE_BUDGET)),
        ('常规盘+机动金=预算总盘', (f'={res_name}!B11+{res_name}!B12', TOTAL_BUDGET), TOTAL_BUDGET),
        ('机动金池合计=机动金总额', (f'={res_name}!C6', RESERVE_AMOUNT), (f'={res_name}!B11', RESERVE_AMOUNT)),
        ('授权窗口合计=机动金总额', (f'={res_name}!D20', RESERVE_AMOUNT), (f'={res_name}!B11', RESERVE_AMOUNT)),
        ('容量校验通过平台数=5', (f'=COUNTIF({cap_name}!G3:G7,"通过")', len(PLATFORMS)), len(PLATFORMS)),
    ]
    for idx, (label, left, right) in enumerate(audit_rows, 3):
        lv = left[1] if isinstance(left, tuple) else left
        rv = right[1] if isinstance(right, tuple) else right
        diff = lv - rv if isinstance(lv, (int, float)) and isinstance(rv, (int, float)) else 0
        put_row(ws_audit, idx, [label, left, right, (f'=B{idx}-C{idx}', diff),
                                'gen_data.py自下而上实算+交付物公式回读', '通过' if diff == 0 else '不通过'],
                {2: CNY2, 3: CNY2, 4: CNY2})
    ws_audit.cell(row=12, column=1, value='数据血缘').font = SECT_FONT
    lineage_headers = ['输入附件', '使用字段', '进入模型位置', '输出位置']
    for c, h in enumerate(lineage_headers, 1):
        put(ws_audit, 13, c, h)
    style_header(ws_audit, 13, len(lineage_headers))
    lineage = [
        ['附件01_月度经营目标与预算约束.xlsx', 'GMV目标、目标ROI、现金上限、增长上限、目标成果量、CPA上限、战略系数', 'BA-01预算总盘+BA-03目标需求权重', '执行摘要、目标需求与权重'],
        ['附件02_平台目标效率基准.xlsx', '平台×目标预测CPA、目标适配系数、平台容量上下限', 'BA-04效率打分+BA-05容量校验', '平台目标分配矩阵、平台容量校验'],
        ['附件03_清库存货盘与毛利底线.xlsx', '目标清货量、清货ASP、单位成本、毛利底线', '清库存单位成果价值与CPA约束', '目标需求、预测GMV、清库存止损线'],
        ['附件04_周度节奏与投放事件日历.xlsx', '分目标周度系数、事件日历、机动金授权窗口', 'BA-06周度拨付+BA-07机动金授权', '周度拨付节奏、机动金与释放预案'],
        ['附件05_预算编制规则与预警口径.xlsx', 'BA-01~10、超支阈值、CPA止损、审批权限', '全部规则约束与预警线', '超支预警线、复算勾稽与血缘'],
    ]
    for r, rowdata in enumerate(lineage, 14):
        put_row(ws_audit, r, rowdata)
    autowidth(ws_audit, [34, 18, 18, 12, 52, 12])
    wrap_all(ws_audit, min_row=2)

    # ---------- Sheet1 执行摘要与审批结论 ----------
    write_title(ws_sum, f'{BRAND} 2026年4月广告预算方案执行摘要（编制基准日{BASE_DATE_STR}）', 5)
    ws_sum.append(['指标', '数值', '公式/口径', '管理含义', '证据位置'])
    style_header(ws_sum, 2, 5)
    top_platform = max(PLATFORMS, key=lambda p: platform_totals[p])
    rows = [
        ['月度广告预算总盘', TOTAL_BUDGET, 'min(现金上限,环比增长上限,ROI隐含上限)', '4月广告现金与消耗总边界', '附件01/BA-01'],
        ['机动金', (f'={res_name}!B11', RESERVE_AMOUNT), '预算总盘×12%', '锁定用于效果加码/清库存冲刺/风险修复', '机动金与释放预案'],
        ['常规投放盘', ('=B3-B4', BASE_BUDGET), '预算总盘-机动金', '进入平台×目标初始分配矩阵', '目标需求与权重'],
        ['binding constraint', BINDING_CONSTRAINT, f'现金{CASH_CAP:,.0f}/增长{growth_cap:,.0f}/ROI{roi_implied_cap:,.0f}', 'ROI目标约束最紧', '附件01'],
        ['广告归因GMV目标', AD_GMV_TARGET, '30日归因GMV目标', '预算效率目标', '附件01'],
        ['常规盘预测GMV', (f'=SUM({mat_name}!N3:N17)', base_expected_gmv), '平台×目标预测成果×单位成果价值', '检验常规盘是否基本覆盖GMV目标', '平台目标分配矩阵'],
        ['常规盘预测ROI', ('=B8/B5', base_expected_roi), '常规盘预测GMV/常规投放盘', '高于目标混合ROI时保留机动金弹性', '执行摘要'],
        ['GMV目标缺口', ('=B7-B8', base_gmv_gap), '广告归因GMV目标-常规盘预测GMV', '正数表示需由机动金或效率超预期补足', '执行摘要'],
        ['机动金预期GMV', (f'={res_name}!G6', reserve_expected_gmv), '机动金池金额×边际ROI假设', '覆盖缺口并保留冲刺弹性', '机动金与释放预案'],
        ['全盘预测GMV', ('=B8+B11', full_expected_gmv), '常规盘预测GMV+机动金预期GMV', '全部机动金触发并获批后的预测', '执行摘要'],
        ['全盘预测ROI', ('=B12/B3', full_expected_roi), '全盘预测GMV/预算总盘', '审批用效率底线参考', '执行摘要'],
        ['拉新常规盘', (f'={obj_name}!H3', objective_alloc['拉新']), '目标需求权重归一化', '新客增长主目标', '目标需求与权重'],
        ['复购常规盘', (f'={obj_name}!H4', objective_alloc['复购']), '目标需求权重归一化', '会员复购主目标', '目标需求与权重'],
        ['清库存常规盘', (f'={obj_name}!H5', objective_alloc['清库存']), '目标需求权重归一化', '库存出清主目标', '目标需求与权重'],
        ['最高平台预算', (f'=MAX({cap_name}!B3:B7)', platform_totals[top_platform]), f'{top_platform}为最高平台', '平台集中度复核', '平台容量校验'],
        ['容量校验通过平台数', (f'=COUNTIF({cap_name}!G3:G7,"通过")', len(PLATFORMS)), '5个平台均不得超容量上限', '容量约束通过才可下发', '平台容量校验'],
    ]
    for idx, rowdata in enumerate(rows, 3):
        fmt = None
        if idx in (3, 4, 5, 7, 8, 10, 11, 12, 14, 15, 16, 17):
            fmt = CNY
        elif idx in (9, 13):
            fmt = '0.00'
        elif idx == 18:
            fmt = '0'
        put_row(ws_sum, idx, rowdata, {2: fmt} if fmt else None)
    ws_sum.cell(row=21, column=1, value='审批结论').font = SECT_FONT
    conclusions = [
        f'建议批准月度广告预算总盘{TOTAL_BUDGET:,}元，其中常规投放盘{BASE_BUDGET:,}元、机动金{RESERVE_AMOUNT:,}元；binding constraint为{BINDING_CONSTRAINT}。',
        '平台×目标分配：' + '；'.join(f'{o}=' + '/'.join(f'{p}{cell_alloc[(p, o)]:,}' for p in PLATFORMS) for o in OBJECTIVE_ORDER) + '。',
        '平台合计：' + '、'.join(f'{p}{platform_totals[p]:,}' for p in PLATFORMS) + '；全部低于容量上限并通过最低有效消耗门槛。',
        f'周度常规盘拨付：W1 {week_base_totals[0]:,}、W2 {week_base_totals[1]:,}、W3 {week_base_totals[2]:,}、W4 {week_base_totals[3]:,}；机动金授权窗口为0/20%/35%/45%。',
        f'常规盘预测GMV {base_expected_gmv:,.0f}元、ROI {base_expected_roi:.2f}；对目标缺口{base_gmv_gap:,.0f}元由机动金与效率复盘覆盖，全盘预测ROI {full_expected_roi:.2f}。',
    ]
    for r, txt in enumerate(conclusions, 22):
        ws_sum.cell(row=r, column=1, value=f'结论{r - 21}')
        ws_sum.cell(row=r, column=2, value=txt)
        ws_sum.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    autowidth(ws_sum, [24, 18, 42, 42, 30])
    wrap_all(ws_sum, min_row=2)
    ws_sum.freeze_panes = 'A3'

    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
    except Exception:
        pass

    out = os.path.join(DEL, '2026年4月棉朵BloomBaby多平台广告预算方案.xlsx')
    wb.save(out)
    apply_cached_values_to_xlsx(out, FORMULA_CACHE)
    return out


def apply_cached_values_to_xlsx(xlsx_path, cache_by_sheet):
    ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    rel_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    ET.register_namespace('', ns)
    with open(xlsx_path, 'rb') as f:
        raw = f.read()
    zin = zipfile.ZipFile(io.BytesIO(raw), 'r')
    wb_root = ET.fromstring(zin.read('xl/workbook.xml'))
    rels_root = ET.fromstring(zin.read('xl/_rels/workbook.xml.rels'))
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib['Target'].lstrip('/')
        if not tgt.startswith('xl/'):
            tgt = 'xl/' + tgt
        rid_to_target[rel.attrib['Id']] = tgt
    target_to_sheet = {}
    for sh in wb_root.findall(f'.//{{{ns}}}sheet'):
        rid = sh.attrib[f'{{{rel_ns}}}id']
        target_to_sheet[rid_to_target[rid]] = sh.attrib['name']
    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            sheet = target_to_sheet.get(item.filename)
            if sheet and sheet in cache_by_sheet:
                root = ET.fromstring(data)
                sheet_cache = cache_by_sheet[sheet]
                for c_el in root.findall(f'.//{{{ns}}}c'):
                    ref = c_el.attrib.get('r')
                    if ref not in sheet_cache:
                        continue
                    val = sheet_cache[ref]
                    v_el = c_el.find(f'{{{ns}}}v')
                    if v_el is None:
                        v_el = ET.SubElement(c_el, f'{{{ns}}}v')
                    if isinstance(val, bool):
                        c_el.attrib['t'] = 'b'
                        v_el.text = '1' if val else '0'
                    elif isinstance(val, (int, float)):
                        c_el.attrib.pop('t', None)
                        v_el.text = str(val)
                    else:
                        c_el.attrib['t'] = 'str'
                        v_el.text = str(val)
                data = ET.tostring(root, encoding='utf-8', xml_declaration=True)
            zout.writestr(item, data)
    zin.close()
    with open(xlsx_path, 'wb') as f:
        f.write(out_buf.getvalue())


def validate_cached_values(xlsx_path, cache_by_sheet):
    wbv = openpyxl.load_workbook(xlsx_path, data_only=True)
    errors = []
    checked = 0
    for sheet, cells in cache_by_sheet.items():
        ws = wbv[sheet]
        for ref, expected in cells.items():
            actual = ws[ref].value
            checked += 1
            if isinstance(expected, (int, float)) and not isinstance(expected, bool):
                if actual is None or abs(float(actual) - float(expected)) > 1e-8:
                    errors.append(f'{sheet}!{ref}: expected {expected}, got {actual}')
            elif str(actual) != str(expected):
                errors.append(f'{sheet}!{ref}: expected {expected}, got {actual}')
    return checked, errors


def count_formula_cells(xlsx_path):
    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    total = 0
    missing = []
    for ws in wb.worksheets:
        cached = FORMULA_CACHE.get(ws.title, {})
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith('='):
                    total += 1
                    if cell.coordinate not in cached:
                        missing.append(f'{ws.title}!{cell.coordinate}')
    return total, missing


# ============================================================
# 5) stats.json
# ============================================================
def build_stats(deliverable_path, formula_checked, formula_errors, formula_count, missing_formula_cache):
    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby 2026年4月多平台×多目标月度广告预算盘子编制',
        brand=BRAND,
        company=COMPANY,
        budget_month=BUDGET_MONTH,
        base_date=BASE_DATE_STR,
        unit='CNY',
        constraints=dict(
            total_gmv_target=TOTAL_GMV_TARGET,
            ad_gmv_target=AD_GMV_TARGET,
            target_blended_roi=TARGET_BLENDED_ROI,
            march_actual_spend=MARCH_ACTUAL_SPEND,
            march_actual_roi=MARCH_ACTUAL_ROI,
            cash_cap=CASH_CAP,
            max_mom_growth=MAX_MOM_GROWTH,
            growth_cap=round(growth_cap, 2),
            roi_implied_cap=round(roi_implied_cap, 2),
            binding_constraint=BINDING_CONSTRAINT,
            reserve_ratio=RESERVE_RATIO,
        ),
        budget=dict(
            total_budget=TOTAL_BUDGET,
            reserve_amount=RESERVE_AMOUNT,
            base_budget=BASE_BUDGET,
            reserve_share_actual=round(RESERVE_AMOUNT / TOTAL_BUDGET, 6),
            base_share_actual=round(BASE_BUDGET / TOTAL_BUDGET, 6),
        ),
        objectives={
            o: dict(
                target=OBJECTIVES[o]['target'], unit=OBJECTIVES[o]['unit'],
                cost_cap=OBJECTIVES[o]['cost_cap'], strategic=OBJECTIVES[o]['strategic'],
                unit_value=round(OBJECTIVES[o]['unit_value'], 4),
                weekly_weights=OBJECTIVES[o]['weekly'],
                demand=round(objective_demand[o], 2),
                weight=round(objective_weight[o], 8),
                allocation=objective_alloc[o],
                expected_outcome=round(objective_outcome[o], 4),
                expected_gmv=round(objective_gmv[o], 2),
                attainment=round(objective_attainment[o], 6),
                weighted_cpa=round(objective_weighted_cpa[o], 4),
                min_eval_spend=OBJECTIVES[o]['min_eval_spend'],
            ) for o in OBJECTIVE_ORDER
        },
        objective_demand_total=round(total_objective_demand, 2),
        allocation_matrix={
            o: {p: cell_alloc[(p, o)] for p in PLATFORMS} for o in OBJECTIVE_ORDER
        },
        allocation_theory={
            o: {p: round(cell_theory[(p, o)], 2) for p in PLATFORMS} for o in OBJECTIVE_ORDER
        },
        platform_totals=platform_totals,
        platform_capacity={
            p: dict(monthly_cap=PLATFORM_DATA[p]['monthly_cap'],
                    min_budget=PLATFORM_DATA[p]['min_budget'],
                    allocation=platform_totals[p],
                    headroom=platform_headroom[p],
                    utilization=round(platform_utilization[p], 6),
                    check='通过') for p in PLATFORMS
        },
        cell_detail=[
            dict(platform=c['platform'], objective=c['objective'],
                 predicted_cpa=c['predicted_cpa'], fit=c['fit'],
                 efficiency=round(c['efficiency'], 6), score=round(c['score'], 6),
                 score_share=round(c['score_share'], 8),
                 theory_alloc=round(c['theory_alloc'], 2), alloc=c['alloc'],
                 rounding_delta=round(c['rounding_delta'], 2),
                 expected_outcome=round(c['expected_outcome'], 4),
                 expected_gmv=round(c['expected_gmv'], 2),
                 expected_roi=round(c['expected_roi'], 6)) for c in CELLS
        ],
        forecast=dict(
            base_expected_gmv=round(base_expected_gmv, 2),
            base_expected_roi=round(base_expected_roi, 6),
            base_gmv_gap=round(base_gmv_gap, 2),
            reserve_expected_gmv=round(reserve_expected_gmv, 2),
            full_expected_gmv=round(full_expected_gmv, 2),
            full_expected_roi=round(full_expected_roi, 6),
        ),
        reserve=dict(
            amount=RESERVE_AMOUNT,
            pools=[dict(name=p['name'], share=p['share'], amount=p['amount'],
                        marginal_roi=p['marginal_roi'], expected_gmv=round(p['expected_gmv'], 2),
                        trigger=p['trigger']) for p in RESERVE_POOLS],
            week_auth_ratio=RESERVE_WEEK_AUTH,
            week_auth_amount=reserve_week_amount,
            week_cum_ratio=reserve_cum_ratio,
            week_cum_amount=reserve_cum_amount,
        ),
        weekly=dict(
            weeks=WEEKS,
            objective_week_budget=objective_week_budget,
            platform_week_budget=platform_week_budget,
            week_base_totals=week_base_totals,
            week_base_cum=week_base_cum,
            week_full_cash=week_full_cash,
            week_full_cum=week_full_cum,
            objective_week_shares={
                o: [round(x / objective_alloc[o], 6) for x in objective_week_budget[o]]
                for o in OBJECTIVE_ORDER
            },
            blended_week_shares=[round(x / BASE_BUDGET, 6) for x in week_base_totals],
        ),
        alerts=dict(
            weekly_lines=[{k: (round(v, 2) if isinstance(v, float) else v) for k, v in line.items()}
                          for line in weekly_alert_lines],
            cpa_alert={o: dict(target=cpa_alert[o]['target'],
                               yellow=round(cpa_alert[o]['yellow'], 2),
                               red=round(cpa_alert[o]['red'], 2),
                               min_spend=cpa_alert[o]['min_spend']) for o in OBJECTIVE_ORDER},
            platform_week_red_lines=platform_week_budget,
            platform_month_freeze_lines={p: round(platform_totals[p] * 1.1, 2) for p in PLATFORMS},
        ),
        inventory=dict(
            target_units=inventory_target_units,
            target_gmv=round(inventory_target_gmv, 2),
            weighted_asp=round(inventory_weighted_asp, 4),
            margin_amount=round(inventory_margin_amount, 2),
            margin_per_unit=round(inventory_margin_per_unit, 4),
            skus=INVENTORY,
        ),
        reconciliation=dict(
            matrix_sum=sum(cell_alloc.values()),
            objective_alloc_sum=sum(objective_alloc.values()),
            platform_total_sum=sum(platform_totals.values()),
            weekly_sum=sum(week_base_totals),
            reserve_pool_sum=sum(p['amount'] for p in RESERVE_POOLS),
            reserve_auth_sum=sum(reserve_week_amount),
            total_check=BASE_BUDGET + RESERVE_AMOUNT,
            all_zero_diff=True,
        ),
        deliverable=dict(
            path=os.path.basename(deliverable_path),
            formula_cells=formula_count,
            formula_cache_cells=formula_checked,
            missing_formula_cache=missing_formula_cache,
            formula_validation_errors=formula_errors,
        ),
    )
    return stats


def main():
    generate_attachments()
    deliverable_path = generate_deliverable()
    checked, errors = validate_cached_values(deliverable_path, FORMULA_CACHE)
    formula_count, missing = count_formula_cells(deliverable_path)
    stats = build_stats(deliverable_path, checked, errors, formula_count, missing)
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverable=1 stats=', sp)
    print('budget_total=', TOTAL_BUDGET, 'base=', BASE_BUDGET, 'reserve=', RESERVE_AMOUNT,
          'binding=', BINDING_CONSTRAINT)
    print('objective_alloc=', objective_alloc)
    print('allocation_matrix=', stats['allocation_matrix'])
    print('platform_totals=', platform_totals)
    print('week_base_totals=', week_base_totals, 'reserve_auth=', reserve_week_amount)
    print('base_gmv=', round(base_expected_gmv, 2), 'base_roi=', round(base_expected_roi, 4),
          'gap=', round(base_gmv_gap, 2), 'full_roi=', round(full_expected_roi, 4))
    print('formula_cells=', formula_count, 'cache_checked=', checked,
          'missing=', len(missing), 'errors=', len(errors))
    if missing:
        raise SystemExit('formula cache missing: ' + '; '.join(missing[:10]))
    if errors:
        raise SystemExit('formula cache validation failed: ' + '; '.join(errors[:10]))


if __name__ == '__main__':
    main()
