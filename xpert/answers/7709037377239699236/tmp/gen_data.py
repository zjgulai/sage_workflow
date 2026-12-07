#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037377239699236 拆解店铺销售目标（P1 meta_hit=true）
# 场景：棉朵BloomBaby 2027年度GMV拆到月×品类×渠道。
# 主线：季节指数 + 618/双11双峰权重 + 同比可行性 + GMV漏斗勾稽。
import json
import os
import sys
from decimal import Decimal, ROUND_HALF_UP, getcontext

from openpyxl import Workbook

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import autowidth, style_header, wrap_all, TITLE_FONT  # noqa: E402

getcontext().prec = 28
D = Decimal
CENT = D('0.01')

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TARGET_TOTAL = D('126000000')
BASELINE_TOTAL = D('105000000')
BASELINE_PROMO_SCALE = D('0.80')
MONTHS = list(range(1, 13))
SEASON = [D(x) for x in ['0.80', '0.72', '0.94', '0.95', '0.98', '1.22', '0.92', '0.90', '0.98', '1.08', '1.38', '1.13']]
AOV_MONTH_FACTOR = [D(x) for x in ['0.98', '0.96', '1.00', '1.01', '1.02', '1.04', '0.99', '0.98', '1.00', '1.02', '1.06', '1.03']]
CVR_MONTH_FACTOR = [D(x) for x in ['1.03', '1.00', '0.99', '1.00', '1.01', '1.05', '0.98', '0.97', '1.00', '1.02', '1.08', '1.01']]

CHANNELS = [
    dict(name='天猫旗舰店', weight=D('0.38'), base_total=D('42000000'), target_total=D('47880000'),
         p618=D('0.35'), p11=D('0.45'), green=D('0.25'), hard=D('0.35'),
         uv_plan=D('0.08'), cvr_plan=D('0.03'), uv_cap=D('0.10'), cvr_cap=D('0.04'), aov_cap=D('0.05'),
         aov0=D('168'), cvr0=D('0.032'), mix=[32, 28, 12, 10, 10, 8]),
    dict(name='京东自营', weight=D('0.25'), base_total=D('26250000'), target_total=D('31500000'),
         p618=D('0.30'), p11=D('0.40'), green=D('0.28'), hard=D('0.38'),
         uv_plan=D('0.12'), cvr_plan=D('0.04'), uv_cap=D('0.15'), cvr_cap=D('0.05'), aov_cap=D('0.05'),
         aov0=D('188'), cvr0=D('0.038'), mix=[30, 35, 10, 8, 8, 9]),
    dict(name='抖音电商', weight=D('0.20'), base_total=D('18900000'), target_total=D('25200000'),
         p618=D('0.45'), p11=D('0.55'), green=D('0.35'), hard=D('0.45'),
         uv_plan=D('0.22'), cvr_plan=D('0.06'), uv_cap=D('0.25'), cvr_cap=D('0.07'), aov_cap=D('0.04'),
         aov0=D('126'), cvr0=D('0.024'), mix=[38, 20, 15, 12, 10, 5]),
    dict(name='私域小程序', weight=D('0.11'), base_total=D('10500000'), target_total=D('13860000'),
         p618=D('0.20'), p11=D('0.30'), green=D('0.32'), hard=D('0.40'),
         uv_plan=D('0.20'), cvr_plan=D('0.05'), uv_cap=D('0.22'), cvr_cap=D('0.06'), aov_cap=D('0.06'),
         aov0=D('155'), cvr0=D('0.065'), mix=[34, 24, 16, 14, 6, 6]),
    dict(name='线下门店', weight=D('0.06'), base_total=D('7350000'), target_total=D('7560000'),
         p618=D('0.10'), p11=D('0.15'), green=D('0.08'), hard=D('0.15'),
         uv_plan=D('0.015'), cvr_plan=D('0.01'), uv_cap=D('0.03'), cvr_cap=D('0.02'), aov_cap=D('0.02'),
         aov0=D('218'), cvr0=D('0.18'), mix=[28, 22, 14, 12, 12, 12]),
]
CH = {c['name']: c for c in CHANNELS}
CHANNEL_NAMES = [c['name'] for c in CHANNELS]

CATS = [
    dict(name='纸尿裤', strategic=D('1.00'), roles={'引流': D('0.70'), '利润': D('0.20'), '形象': D('0.10'), '清仓': D('0.00')},
         factors=[D(x) for x in ['1.02', '0.98', '1.00', '1.00', '1.01', '1.05', '1.00', '1.00', '1.01', '1.03', '1.08', '1.03']]),
    dict(name='奶粉', strategic=D('0.98'), roles={'引流': D('0.10'), '利润': D('0.80'), '形象': D('0.10'), '清仓': D('0.00')},
         factors=[D(x) for x in ['1.04', '1.00', '1.01', '0.99', '0.98', '1.03', '0.98', '0.98', '1.00', '1.02', '1.06', '1.04']]),
    dict(name='辅食', strategic=D('1.08'), roles={'引流': D('0.40'), '利润': D('0.50'), '形象': D('0.10'), '清仓': D('0.00')},
         factors=[D(x) for x in ['0.94', '0.92', '1.04', '1.06', '1.08', '1.03', '1.02', '1.02', '1.05', '1.04', '1.00', '0.98']]),
    dict(name='洗护', strategic=D('1.05'), roles={'引流': D('0.20'), '利润': D('0.60'), '形象': D('0.10'), '清仓': D('0.10')},
         factors=[D(x) for x in ['1.06', '1.02', '0.98', '0.96', '0.98', '1.00', '1.05', '1.06', '1.00', '0.98', '1.02', '1.08']]),
    dict(name='玩具', strategic=D('1.12'), roles={'引流': D('0.15'), '利润': D('0.30'), '形象': D('0.40'), '清仓': D('0.15')},
         factors=[D(x) for x in ['1.10', '1.06', '0.92', '0.90', '0.95', '1.20', '0.90', '0.88', '0.94', '1.02', '1.18', '1.16']]),
    dict(name='出行装备', strategic=D('1.10'), roles={'引流': D('0.05'), '利润': D('0.45'), '形象': D('0.40'), '清仓': D('0.10')},
         factors=[D(x) for x in ['0.90', '0.85', '1.05', '1.12', '1.18', '1.10', '1.12', '1.10', '1.05', '0.96', '0.90', '0.88']]),
]
CAT_NAMES = [c['name'] for c in CATS]
CAT = {c['name']: c for c in CATS}
ROLES = ['引流', '利润', '形象', '清仓']


def q2(v: Decimal) -> Decimal:
    return v.quantize(CENT, rounding=ROUND_HALF_UP)


def allocate(total: Decimal, weights: list[Decimal]) -> list[Decimal]:
    values = [q2(total * w) for w in weights]
    values[-1] += total - sum(values)
    return values


def month_weights(ch: dict, promo_scale: Decimal) -> tuple[list[Decimal], list[Decimal]]:
    raw = []
    for idx, season in enumerate(SEASON):
        value = season
        if idx == 5:
            value *= D('1') + ch['p618'] * promo_scale
        if idx == 10:
            value *= D('1') + ch['p11'] * promo_scale
        raw.append(value)
    total = sum(raw)
    return raw, [x / total for x in raw]


def pct(v: Decimal, digits: int = 4) -> float:
    return float((v * 100).quantize(D('0.' + '0' * (digits - 1) + '1'), rounding=ROUND_HALF_UP))


def num(v):
    if isinstance(v, Decimal):
        return float(v)
    return v


def vals(row: dict, keys: list[str]) -> list:
    return [row.get(k, '') for k in keys]


PCT_KEYS = ('占比', '权重', '转化率', '增长率', '同比', '贡献度', '提升', '增速')
MONEY_KEYS = ('GMV', '金额', '客单价', '目标', '基线', '增量', '差额')


def cell_format(header: str, value) -> str:
    if isinstance(value, int) and not isinstance(value, bool):
        return '#,##0'
    if isinstance(value, (float, Decimal)):
        if any(k in header for k in PCT_KEYS) and '系数' not in header:
            return '0.0000%'
        if any(k in header for k in MONEY_KEYS):
            return '#,##0.00'
        if '系数' in header or '指数' in header:
            return '0.0000'
        return '0.000000'
    return 'General'


def write_table(ws, title: str, headers: list[str], rows: list[list], widths: list[float], start_row: int = 1) -> int:
    ws.cell(row=start_row, column=1, value=title).font = TITLE_FONT
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=len(headers))
    header_row = start_row + 1
    for col, header in enumerate(headers, 1):
        ws.cell(row=header_row, column=col, value=header)
    style_header(ws, header_row, len(headers))
    for r_idx, row in enumerate(rows, header_row + 1):
        for c_idx, value in enumerate(row, 1):
            cell = ws.cell(row=r_idx, column=c_idx, value=num(value))
            fmt = cell_format(headers[c_idx - 1], value)
            if fmt != 'General':
                cell.number_format = fmt
    autowidth(ws, widths)
    wrap_all(ws, header_row + 1)
    ws.freeze_panes = f'A{header_row + 1}'
    return header_row + len(rows) + 2


def save_wb(wb: Workbook, path: str) -> None:
    wb.save(path)


# ============================================================
# 1. 基线与目标：渠道×月份
# ============================================================
baseline_cm = []
target_cm = []
weight_rows = []
for ch in CHANNELS:
    base_raw, base_w = month_weights(ch, BASELINE_PROMO_SCALE)
    target_raw, target_w = month_weights(ch, D('1'))
    base_amounts = allocate(ch['base_total'], base_w)
    target_amounts = allocate(ch['target_total'], target_w)
    for idx in MONTHS:
        mi = idx - 1
        baseline_cm.append(dict(channel=ch['name'], month_index=idx, month=f'2026-{idx:02d}',
                                season=SEASON[mi], raw_weight=base_raw[mi], norm_weight=base_w[mi],
                                gmv=base_amounts[mi], data_type='实际' if idx <= 11 else '滚动预测'))
        target_cm.append(dict(channel=ch['name'], month_index=idx, month=f'2027-{idx:02d}',
                              season=SEASON[mi], raw_weight=target_raw[mi], norm_weight=target_w[mi],
                              gmv=target_amounts[mi]))
        weight_rows.append(dict(channel=ch['name'], month_index=idx, month=f'2027-{idx:02d}',
                                season=SEASON[mi], coef618=ch['p618'], coef11=ch['p11'],
                                raw_weight=target_raw[mi], norm_weight=target_w[mi], target_gmv=target_amounts[mi]))

base_cm_map = {(r['channel'], r['month_index']): r for r in baseline_cm}
target_cm_map = {(r['channel'], r['month_index']): r for r in target_cm}
assert sum(r['gmv'] for r in baseline_cm) == BASELINE_TOTAL
assert sum(r['gmv'] for r in target_cm) == TARGET_TOTAL

# ============================================================
# 2. 2026 基线漏斗：UV、订单、转化率、客单价
# ============================================================
funnel_rows = []
for r in baseline_cm:
    ch = CH[r['channel']]
    mi = r['month_index'] - 1
    desired_aov = ch['aov0'] * AOV_MONTH_FACTOR[mi]
    orders = int((r['gmv'] / desired_aov).quantize(D('1'), rounding=ROUND_HALF_UP))
    desired_cvr = ch['cvr0'] * CVR_MONTH_FACTOR[mi]
    uv = int((D(orders) / desired_cvr).quantize(D('1'), rounding=ROUND_HALF_UP))
    cvr = D(orders) / D(uv)
    aov = r['gmv'] / D(orders)
    recompute = D(uv) * cvr * aov
    funnel_rows.append(dict(channel=r['channel'], month_index=r['month_index'], month=r['month'], data_type=r['data_type'],
                            uv=uv, orders=orders, cvr=cvr, aov=aov, gmv=r['gmv'],
                            recompute=recompute, diff=recompute - r['gmv']))

funnel_channel = []
for ch in CHANNELS:
    rows = [r for r in funnel_rows if r['channel'] == ch['name']]
    gmv = sum(r['gmv'] for r in rows)
    uv = sum(r['uv'] for r in rows)
    orders = sum(r['orders'] for r in rows)
    funnel_channel.append(dict(channel=ch['name'], uv=uv, orders=orders, cvr=D(orders) / D(uv),
                               aov=gmv / D(orders), gmv=gmv))
overall_uv = sum(r['uv'] for r in funnel_channel)
overall_orders = sum(r['orders'] for r in funnel_channel)
overall_cvr = D(overall_orders) / D(overall_uv)
overall_aov = BASELINE_TOTAL / D(overall_orders)

# ============================================================
# 3. 2026 渠道×品类结构
# ============================================================
base_cat_rows = []
base_cat_totals = {c: D('0') for c in CAT_NAMES}
for ch in CHANNELS:
    shares = [D(x) / D('100') for x in ch['mix']]
    amounts = allocate(ch['base_total'], shares)
    for cat_name, share, amount in zip(CAT_NAMES, shares, amounts):
        row = dict(channel=ch['name'], category=cat_name, channel_gmv=ch['base_total'],
                   share=share, gmv=amount)
        base_cat_rows.append(row)
        base_cat_totals[cat_name] += amount
assert sum(base_cat_totals.values()) == BASELINE_TOTAL

# ============================================================
# 4. 2027 月×渠道×品类目标明细
# ============================================================
detail_rows = []
cat_totals = {c: D('0') for c in CAT_NAMES}
for tr in target_cm:
    ch = CH[tr['channel']]
    mi = tr['month_index'] - 1
    raw_weights = []
    base_shares = []
    for cat_idx, cat in enumerate(CATS):
        base_share = D(ch['mix'][cat_idx]) / D('100')
        raw = base_share * cat['strategic'] * cat['factors'][mi]
        base_shares.append(base_share)
        raw_weights.append(raw)
    weight_sum = sum(raw_weights)
    norm_weights = [x / weight_sum for x in raw_weights]
    amounts = allocate(tr['gmv'], norm_weights)
    for cat_idx, cat in enumerate(CATS):
        detail_rows.append(dict(month=tr['month'], month_index=tr['month_index'], channel=tr['channel'], category=cat['name'],
                                month_channel_gmv=tr['gmv'], base_share=base_shares[cat_idx],
                                strategic=cat['strategic'], month_factor=cat['factors'][mi],
                                raw_weight=raw_weights[cat_idx], norm_weight=norm_weights[cat_idx], gmv=amounts[cat_idx]))
        cat_totals[cat['name']] += amounts[cat_idx]

detail_rows.sort(key=lambda r: (r['month_index'], CHANNEL_NAMES.index(r['channel']), CAT_NAMES.index(r['category'])))
for i, row in enumerate(detail_rows, 1):
    row['row_no'] = i
assert len(detail_rows) == 360
assert sum(r['gmv'] for r in detail_rows) == TARGET_TOTAL
sample = next(r for r in detail_rows if r['month'] == '2027-01' and r['channel'] == '天猫旗舰店' and r['category'] == '纸尿裤')
assert sample['gmv'] == D('914911.80')

role_totals = {role: D('0') for role in ROLES}
for cat in CATS:
    for role in ROLES:
        role_totals[role] += cat_totals[cat['name']] * cat['roles'][role]
role_totals = {k: q2(v) for k, v in role_totals.items()}
assert sum(role_totals.values()) == TARGET_TOTAL

# ============================================================
# 5. 同比可行性与漏斗驱动
# ============================================================
feasibility_rows = []
status_counts = {'绿色': 0, '黄色': 0, '红色': 0}
for ch in CHANNELS:
    for mi in MONTHS:
        base = base_cm_map[(ch['name'], mi)]['gmv']
        target = target_cm_map[(ch['name'], mi)]['gmv']
        growth = target / base - D('1')
        if growth <= ch['green']:
            status = '绿色'
            action = '常规跟踪'
        elif growth <= ch['hard']:
            status = '黄色'
            action = '大促资源前置锁定，月度例会跟踪'
        else:
            status = '红色'
            action = '超出硬上限，须重算目标或补充资源证据'
        status_counts[status] += 1
        feasibility_rows.append(dict(channel=ch['name'], month_index=mi, month=f'2027-{mi:02d}', base_gmv=base,
                                     target_gmv=target, growth=growth, green_cap=ch['green'], hard_cap=ch['hard'],
                                     status=status, action=action))
assert status_counts == {'绿色': 56, '黄色': 4, '红色': 0}

driver_rows = []
for ch in CHANNELS:
    growth = ch['target_total'] / ch['base_total'] - D('1')
    aov_lift = (D('1') + growth) / (D('1') + ch['uv_plan']) / (D('1') + ch['cvr_plan']) - D('1')
    restored = (D('1') + ch['uv_plan']) * (D('1') + ch['cvr_plan']) * (D('1') + aov_lift) - D('1')
    driver_rows.append(dict(channel=ch['name'], target_growth=growth, uv_plan=ch['uv_plan'], cvr_plan=ch['cvr_plan'],
                            aov_lift=aov_lift, restored=restored, uv_cap=ch['uv_cap'], cvr_cap=ch['cvr_cap'], aov_cap=ch['aov_cap'],
                            pass_flag='通过' if ch['uv_plan'] <= ch['uv_cap'] and ch['cvr_plan'] <= ch['cvr_cap'] and aov_lift <= ch['aov_cap'] else '超限'))

target_month_totals = {mi: sum(target_cm_map[(ch, mi)]['gmv'] for ch in CHANNEL_NAMES) for mi in MONTHS}
base_month_totals = {mi: sum(base_cm_map[(ch, mi)]['gmv'] for ch in CHANNEL_NAMES) for mi in MONTHS}
peak_target = target_month_totals[6] + target_month_totals[11]
peak_base = base_month_totals[6] + base_month_totals[11]
assert peak_target == D('34728520.84')
assert peak_base == D('27741017.79')

# ============================================================
# 6. 附件01：年度目标与拆解规则
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = '目标与口径'
write_table(ws, '2027年度GMV目标与口径', ['项目', '取值', '说明'], [
    ['计划基准日', '2026-12-01', '经营委员会年度规划评审基准'],
    ['目标年', '2027', '自然年'],
    ['2027年度GMV目标', TARGET_TOTAL, '支付GMV，未扣退款，人民币含税'],
    ['2026基线GMV', BASELINE_TOTAL, '2026-01~11实际 + 2026-12滚动预测'],
    ['年度同比增速', TARGET_TOTAL / BASELINE_TOTAL - D('1'), '目标/基线-1'],
    ['最小拆解粒度', '5渠道×12月×6品类=360行', '月×渠道×品类'],
    ['渠道范围', '天猫旗舰店、京东自营、抖音电商、私域小程序、线下门店', '共5类渠道'],
    ['品类范围', '纸尿裤、奶粉、辅食、洗护、玩具、出行装备', '共6个品类'],
], [24, 44, 58])
ws = wb.create_sheet('拆解规则')
write_table(ws, '年度GMV拆解规则R-01~R-09', ['规则', '名称', '公式/口径', '输出'], [
    ['R-01', 'GMV口径', '支付GMV；未扣退款；人民币含税；线下按收银GMV', '统一金额口径'],
    ['R-02', '年度渠道拆解', '渠道年度目标=年度目标×批准渠道权重', '5个渠道年度目标'],
    ['R-03', '月度权重', '季节指数×(6月乘1+618系数、11月乘1+双11系数)，按渠道归一化；2026基线大促系数=同系数×80%', '渠道×月权重'],
    ['R-04', '品类拆解', '品类原始权重=2026渠道品类占比×品类战略系数×品类月度季节系数；在渠道×月内归一化', '360行明细'],
    ['R-05', '舍入', '金额保留分；每个层级尾差归入该层级最后一个成员', '分位闭合'],
    ['R-06', '同比校验', '2027渠道×月目标/2026同渠道同月基线-1；低于绿色上限为绿色，低于硬上限为黄色，否则红色', '60个状态'],
    ['R-07', '漏斗校验', '(1+UV增速)×(1+转化率相对提升)×(1+客单价提升)-1=GMV增速', '增长驱动可行性'],
    ['R-08', '角色贡献', '品类GMV×角色贡献矩阵后按角色汇总', '引流/利润/形象/清仓'],
    ['R-09', '闭环', '年度=渠道=月度=品类=角色=360行明细合计', '可下发交付物'],
], [10, 20, 90, 28])
ws = wb.create_sheet('渠道年度权重')
rows = []
for ch in CHANNELS:
    growth = ch['target_total'] / ch['base_total'] - D('1')
    rows.append([ch['name'], ch['weight'], ch['base_total'], ch['target_total'], growth,
                 '内容与货架协同' if ch['name'] == '抖音电商' else '会员复购扩容' if ch['name'] == '私域小程序' else '经营委员会批准权重'])
write_table(ws, '2027渠道年度目标权重', ['渠道', '批准权重', '2026基线GMV', '2027目标GMV', '同比增速', '权重依据'], rows,
            [18, 14, 18, 18, 14, 36])
ws = wb.create_sheet('舍入与勾稽')
write_table(ws, '舍入与勾稽控制', ['控制项', '规则', '容差'], [
    ['金额单位', '元人民币，保留至分', '±0.05元'],
    ['层级尾差', '每个层级尾差归入最后一个成员：渠道层为线下门店，月份层为12月，品类层为出行装备', '0元闭合'],
    ['比例口径', '百分比分母必须标注；权重按渠道或渠道×月局部归一化', '±0.02pct'],
    ['漏斗口径', 'GMV=UV×转化率×客单价；转化率=订单数/UV；客单价=GMV/订单数', '±0.05元'],
], [24, 90, 20])
save_wb(wb, os.path.join(ATT, '附件01_年度目标与拆解规则.xlsx'))

# ============================================================
# 7. 附件02：2026渠道月度经营漏斗
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = '月度漏斗明细'
headers = ['渠道', '月份', '数据类型', 'UV', '订单数', '转化率', '客单价', 'GMV', '漏斗复算GMV', '漏斗差异']
rows = [vals(r, ['channel', 'month', 'data_type', 'uv', 'orders', 'cvr', 'aov', 'gmv', 'recompute', 'diff']) for r in funnel_rows]
write_table(ws, '2026渠道月度经营漏斗（01~11实际，12滚动预测）', headers, rows,
            [18, 12, 12, 14, 12, 12, 14, 16, 16, 12])
ws = wb.create_sheet('渠道年度汇总')
rows = [vals(r, ['channel', 'uv', 'orders', 'cvr', 'aov', 'gmv']) for r in funnel_channel]
rows.append(['合计', overall_uv, overall_orders, overall_cvr, overall_aov, BASELINE_TOTAL])
write_table(ws, '2026渠道年度漏斗汇总', ['渠道', 'UV', '订单数', '转化率', '客单价', 'GMV'], rows,
            [18, 16, 14, 12, 14, 16])
ws = wb.create_sheet('月度合计')
rows = []
for mi in MONTHS:
    rows.append([f'2026-{mi:02d}', base_month_totals[mi], base_month_totals[mi] / BASELINE_TOTAL])
write_table(ws, '2026月度GMV合计', ['月份', 'GMV', '全年占比'], rows, [14, 16, 14])
save_wb(wb, os.path.join(ATT, '附件02_2026渠道月度经营漏斗.xlsx'))

# ============================================================
# 8. 附件03：2026渠道品类销售结构
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = '渠道品类GMV'
rows = [vals(r, ['channel', 'category', 'channel_gmv', 'share', 'gmv']) for r in base_cat_rows]
write_table(ws, '2026渠道×品类GMV结构', ['渠道', '品类', '渠道年度GMV', '品类占比', '品类GMV'], rows,
            [18, 14, 18, 14, 16])
ws = wb.create_sheet('品类年度汇总')
rows = []
for cat in CAT_NAMES:
    rows.append([cat, base_cat_totals[cat], base_cat_totals[cat] / BASELINE_TOTAL])
write_table(ws, '2026品类年度汇总', ['品类', 'GMV', '全年占比'], rows, [14, 16, 14])
ws = wb.create_sheet('渠道品类占比透视')
rows = []
for ch in CHANNELS:
    rows.append([ch['name']] + [D(x) / D('100') for x in ch['mix']])
write_table(ws, '渠道品类占比透视', ['渠道'] + CAT_NAMES, rows, [18, 12, 12, 12, 12, 12, 12])
save_wb(wb, os.path.join(ATT, '附件03_2026渠道品类销售结构.xlsx'))

# ============================================================
# 9. 附件04：季节指数与大促权重
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = '月度季节指数'
rows = [[f'{mi:02d}月', SEASON[mi - 1], '年货节低位回补' if mi == 1 else '618大促月' if mi == 6 else '双11大促月' if mi == 11 else '常规季节指数'] for mi in MONTHS]
rows.append(['合计', sum(SEASON), '指数均值=1，合计=12.00'])
write_table(ws, '月度季节指数', ['月份', '季节指数', '说明'], rows, [12, 14, 40])
ws = wb.create_sheet('渠道大促系数')
rows = []
for ch in CHANNELS:
    rows.append([ch['name'], ch['p618'], ch['p11'], ch['p618'] * BASELINE_PROMO_SCALE, ch['p11'] * BASELINE_PROMO_SCALE,
                 '2027计划系数；2026基线按80%还原'])
write_table(ws, '渠道618/双11大促系数', ['渠道', '2027年618系数', '2027年双11系数', '2026年618系数', '2026年双11系数', '说明'], rows,
            [18, 16, 16, 16, 16, 40])
ws = wb.create_sheet('品类月度系数')
rows = []
for cat in CATS:
    for mi in MONTHS:
        rows.append([cat['name'], f'{mi:02d}月', cat['factors'][mi - 1]])
write_table(ws, '品类×月份季节系数', ['品类', '月份', '品类月度系数'], rows, [14, 12, 16])
ws = wb.create_sheet('参数使用样例')
write_table(ws, '权重参数使用样例', ['步骤', '公式', '样例'], [
    ['月度原始权重', '季节指数×(1+大促系数)', '天猫6月=1.22×(1+0.35)=1.6470'],
    ['月度归一化权重', '当月原始权重/该渠道12个月原始权重合计', '按渠道分别归一化'],
    ['品类原始权重', '2026渠道品类占比×品类战略系数×品类月度系数', '2027-01天猫纸尿裤=0.32×1.00×1.02=0.3264'],
    ['品类归一化权重', '品类原始权重/该渠道×月6品类原始权重合计', '2027-01天猫纸尿裤=0.3264/1.047300=31.1659%'],
], [18, 56, 70])
save_wb(wb, os.path.join(ATT, '附件04_季节指数与大促权重.xlsx'))

# ============================================================
# 10. 附件05：同比基数与资源约束
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = '增长阈值'
rows = []
for ch in CHANNELS:
    rows.append(['渠道×月份', ch['name'], ch['green'], ch['hard'], '绿色≤绿色上限；绿色上限<黄色≤硬上限；红色>硬上限'])
rows.append(['渠道年度', '全部渠道', D('0.30'), D('0.40'), '年度增长>30%进入黄色关注，>40%进入红色'])
write_table(ws, '同比增长可行性阈值', ['层级', '渠道', '绿色上限', '月度/年度硬上限', '判定规则'], rows,
            [16, 18, 14, 16, 66])
ws = wb.create_sheet('漏斗驱动参数')
rows = []
for ch in CHANNELS:
    rows.append([ch['name'], ch['uv_plan'], ch['cvr_plan'], ch['uv_cap'], ch['cvr_cap'], ch['aov_cap'],
                 '客单价提升由GMV增速和UV/转化率假设倒推'])
write_table(ws, '2027漏斗驱动假设与上限', ['渠道', 'UV增速假设', '转化率相对提升假设', 'UV增速上限', '转化率相对提升上限', '客单价提升上限', '说明'], rows,
            [18, 16, 18, 16, 18, 18, 48])
ws = wb.create_sheet('品类战略与角色')
rows = []
for cat in CATS:
    rows.append([cat['name'], cat['strategic'], cat['roles']['引流'], cat['roles']['利润'], cat['roles']['形象'], cat['roles']['清仓']])
write_table(ws, '品类战略系数与角色贡献矩阵', ['品类', '战略系数', '引流占比', '利润占比', '形象占比', '清仓占比'], rows,
            [14, 14, 12, 12, 12, 12])
ws = wb.create_sheet('资源约束说明')
write_table(ws, '资源约束与评审动作', ['对象', '约束/动作', '触发条件'], [
    ['抖音电商', '618与双11直播排期、达人组合、投流预算须在2027-04前锁定', '任一渠道×月状态为黄色或红色'],
    ['私域小程序', '会员触达频次、社群承接和客服容量须在2027-05前扩容', '私域大促月同比超过绿色上限'],
    ['线下门店', '不追求高增，重点验证坪效、库存周转和到店转化', '年度增速低于5%'],
    ['全渠道', '月度滚动复核目标达成、流量成本、转化率和客单价', '连续2个月偏差超过±5%'],
], [18, 70, 42])
save_wb(wb, os.path.join(ATT, '附件05_同比基数与资源约束.xlsx'))

# ============================================================
# 11. 交付物：2027年度GMV目标拆解表
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = '拆解总览'
overview_rows = [
    ['2027年度GMV目标', TARGET_TOTAL, '年度=渠道=月度=品类=角色=明细合计'],
    ['2026基线GMV', BASELINE_TOTAL, '01~11实际+12滚动预测'],
    ['年度同比增速', TARGET_TOTAL / BASELINE_TOTAL - D('1'), '126,000,000/105,000,000-1'],
    ['最小粒度', '360行', '5渠道×12月×6品类'],
    ['6月目标/占比', target_month_totals[6], '占全年' + f"{pct(target_month_totals[6] / TARGET_TOTAL):.4f}%"],
    ['11月目标/占比', target_month_totals[11], '占全年' + f"{pct(target_month_totals[11] / TARGET_TOTAL):.4f}%"],
    ['618+双11双峰合计', peak_target, f"占全年{pct(peak_target / TARGET_TOTAL):.4f}%；2026为{pct(peak_base / BASELINE_TOTAL):.4f}%"],
    ['同比可行性', '绿色56/黄色4/红色0', '年度可行、月度条件可行'],
    ['漏斗勾稽', '订单×客单价=105,000,000元', '2026基线闭环'],
]
write_table(ws, '2027年度GMV目标拆解总览', ['指标', '数值', '说明'], overview_rows, [28, 28, 66])

ws = wb.create_sheet('渠道年度目标')
rows = []
for ch in CHANNELS:
    growth = ch['target_total'] / ch['base_total'] - D('1')
    annual_status = '绿色' if growth <= D('0.30') else ('黄色' if growth <= D('0.40') else '红色')
    rows.append([ch['name'], ch['weight'], ch['base_total'], ch['target_total'], growth, ch['target_total'] - ch['base_total'], annual_status])
rows.append(['合计', D('1'), BASELINE_TOTAL, TARGET_TOTAL, TARGET_TOTAL / BASELINE_TOTAL - D('1'), TARGET_TOTAL - BASELINE_TOTAL, '绿色'])
write_table(ws, '渠道年度目标拆解', ['渠道', '批准权重', '2026基线GMV', '2027目标GMV', '同比增速', '增量GMV', '年度状态'], rows,
            [18, 14, 18, 18, 14, 18, 12])

ws = wb.create_sheet('渠道月度权重')
headers = ['渠道', '月份', '季节指数', '618系数', '双11系数', '原始权重', '归一化权重', '目标GMV']
rows = [vals(r, ['channel', 'month', 'season', 'coef618', 'coef11', 'raw_weight', 'norm_weight', 'target_gmv']) for r in weight_rows]
write_table(ws, '渠道月度权重计算明细', headers, rows, [18, 12, 12, 12, 12, 14, 14, 16])

ws = wb.create_sheet('渠道月度目标')
rows = []
for fr in sorted(feasibility_rows, key=lambda x: (x['month_index'], CHANNEL_NAMES.index(x['channel']))):
    rows.append([fr['month'], fr['channel'], fr['base_gmv'], fr['target_gmv'], fr['growth'], fr['status']])
write_table(ws, '渠道月度目标与同比', ['月份', '渠道', '2026基线GMV', '2027目标GMV', '同比增速', '状态'], rows,
            [12, 18, 18, 18, 14, 12])

ws = wb.create_sheet('月渠道品类明细')
headers = ['行号', '月份', '渠道', '品类', '渠道月目标GMV', '2026品类占比', '战略系数', '品类月度系数', '原始权重', '归一化权重', '目标GMV']
rows = [vals(r, ['row_no', 'month', 'channel', 'category', 'month_channel_gmv', 'base_share', 'strategic', 'month_factor', 'raw_weight', 'norm_weight', 'gmv']) for r in detail_rows]
write_table(ws, '月×渠道×品类目标明细（360行）', headers, rows,
            [8, 12, 18, 14, 18, 16, 12, 14, 14, 14, 16])

ws = wb.create_sheet('品类角色汇总')
cat_rows = []
for cat in CATS:
    name = cat['name']
    cat_rows.append([name, base_cat_totals[name], cat_totals[name], cat_totals[name] / TARGET_TOTAL,
                     cat_totals[name] / base_cat_totals[name] - D('1'), cat['strategic']])
next_row = write_table(ws, '2027品类目标汇总', ['品类', '2026基线GMV', '2027目标GMV', '目标占比', '同比增速', '战略系数'], cat_rows,
                       [14, 18, 18, 14, 14, 12], 1)
role_rows = [[role, role_totals[role], role_totals[role] / TARGET_TOTAL] for role in ROLES]
role_rows.append(['合计', sum(role_totals.values()), sum(role_totals.values()) / TARGET_TOTAL])
write_table(ws, '品类角色贡献汇总', ['角色', '贡献GMV', '贡献度'], role_rows, [14, 18, 14], next_row)

ws = wb.create_sheet('同比可行性校验')
headers = ['渠道', '月份', '2026基线GMV', '2027目标GMV', '同比增速', '绿色上限', '硬上限', '状态', '动作']
rows = [vals(r, ['channel', 'month', 'base_gmv', 'target_gmv', 'growth', 'green_cap', 'hard_cap', 'status', 'action']) for r in feasibility_rows]
write_table(ws, '渠道×月份同比可行性校验（60格）', headers, rows,
            [18, 12, 18, 18, 14, 12, 12, 10, 42])

ws = wb.create_sheet('漏斗勾稽与口径')
funnel_sum_rows = [vals(r, ['channel', 'uv', 'orders', 'cvr', 'aov', 'gmv']) for r in funnel_channel]
funnel_sum_rows.append(['合计', overall_uv, overall_orders, overall_cvr, overall_aov, BASELINE_TOTAL])
next_row = write_table(ws, '2026基线漏斗汇总', ['渠道', 'UV', '订单数', '转化率', '客单价', 'GMV'], funnel_sum_rows,
                       [18, 16, 14, 12, 14, 16], 1)
driver_out = []
for r in driver_rows:
    driver_out.append([r['channel'], r['target_growth'], r['uv_plan'], r['cvr_plan'], r['aov_lift'], r['restored'], r['pass_flag']])
next_row = write_table(ws, '2027增长驱动复原（UV/转化率/客单价）', ['渠道', '目标GMV增速', 'UV增速', '转化率相对提升', '客单价提升', '复原GMV增速', '校验'], driver_out,
                       [18, 14, 12, 14, 14, 14, 10], next_row)
recon_rows = [
    ['年度目标=渠道合计', TARGET_TOTAL, sum(ch['target_total'] for ch in CHANNELS), TARGET_TOTAL - sum(ch['target_total'] for ch in CHANNELS)],
    ['年度目标=月度合计', TARGET_TOTAL, sum(target_month_totals.values()), TARGET_TOTAL - sum(target_month_totals.values())],
    ['年度目标=品类合计', TARGET_TOTAL, sum(cat_totals.values()), TARGET_TOTAL - sum(cat_totals.values())],
    ['年度目标=角色合计', TARGET_TOTAL, sum(role_totals.values()), TARGET_TOTAL - sum(role_totals.values())],
    ['年度目标=360行明细合计', TARGET_TOTAL, sum(r['gmv'] for r in detail_rows), TARGET_TOTAL - sum(r['gmv'] for r in detail_rows)],
]
write_table(ws, '分层勾稽校验', ['校验项', '上层金额', '下层合计', '差异'], recon_rows, [30, 18, 18, 14], next_row)

save_wb(wb, os.path.join(DEL, '2027年度GMV目标拆解表.xlsx'))

# ============================================================
# 12. stats.json：数字自洽证据
# ============================================================
def money(v: Decimal) -> float:
    return float(q2(v))


stats = {
    'tid': '7709037377239699236',
    'scenario': '2027年度GMV拆解到月×品类×渠道：季节指数+618/双11双峰权重+同比可行性校验',
    'annual': {
        'target_gmv': money(TARGET_TOTAL),
        'baseline_gmv': money(BASELINE_TOTAL),
        'growth_pct': pct(TARGET_TOTAL / BASELINE_TOTAL - D('1')),
        'granularity_rows': len(detail_rows),
    },
    'channel_targets': {
        ch['name']: {
            'weight_pct': pct(ch['weight']),
            'baseline_gmv': money(ch['base_total']),
            'target_gmv': money(ch['target_total']),
            'growth_pct': pct(ch['target_total'] / ch['base_total'] - D('1')),
        } for ch in CHANNELS
    },
    'monthly_target': {
        f'2027-{mi:02d}': {
            'gmv': money(target_month_totals[mi]),
            'share_pct': pct(target_month_totals[mi] / TARGET_TOTAL),
            'yoy_pct': pct(target_month_totals[mi] / base_month_totals[mi] - D('1')),
        } for mi in MONTHS
    },
    'promo_peak': {
        'jun_target_gmv': money(target_month_totals[6]),
        'jun_share_pct': pct(target_month_totals[6] / TARGET_TOTAL),
        'nov_target_gmv': money(target_month_totals[11]),
        'nov_share_pct': pct(target_month_totals[11] / TARGET_TOTAL),
        'combined_target_gmv': money(peak_target),
        'combined_target_share_pct': pct(peak_target / TARGET_TOTAL),
        'combined_baseline_gmv': money(peak_base),
        'combined_baseline_share_pct': pct(peak_base / BASELINE_TOTAL),
        'share_increase_pct_point': round(pct(peak_target / TARGET_TOTAL) - pct(peak_base / BASELINE_TOTAL), 4),
    },
    'category_totals': {
        cat: {
            'target_gmv': money(cat_totals[cat]),
            'share_pct': pct(cat_totals[cat] / TARGET_TOTAL),
            'baseline_gmv': money(base_cat_totals[cat]),
            'growth_pct': pct(cat_totals[cat] / base_cat_totals[cat] - D('1')),
        } for cat in CAT_NAMES
    },
    'role_totals': {
        role: {'gmv': money(role_totals[role]), 'share_pct': pct(role_totals[role] / TARGET_TOTAL)} for role in ROLES
    },
    'feasibility': {
        'green': status_counts['绿色'],
        'yellow': status_counts['黄色'],
        'red': status_counts['红色'],
        'yellow_cells': [
            {'channel': r['channel'], 'month': r['month'], 'growth_pct': pct(r['growth'])}
            for r in feasibility_rows if r['status'] == '黄色'
        ],
    },
    'funnel': {
        'baseline_total': {
            'uv': overall_uv,
            'orders': overall_orders,
            'cvr_pct': pct(overall_cvr),
            'aov': round(float(overall_aov), 4),
            'gmv': money(BASELINE_TOTAL),
        },
        'driver_decomposition': {
            r['channel']: {
                'uv_growth_pct': pct(r['uv_plan']),
                'cvr_lift_pct': pct(r['cvr_plan']),
                'aov_lift_pct': pct(r['aov_lift']),
                'restored_growth_pct': pct(r['restored']),
                'pass': r['pass_flag'],
            } for r in driver_rows
        },
    },
    'reconciliation': {
        'detail_rows': len(detail_rows),
        'detail_sum': money(sum(r['gmv'] for r in detail_rows)),
        'channel_sum': money(sum(ch['target_total'] for ch in CHANNELS)),
        'month_sum': money(sum(target_month_totals.values())),
        'category_sum': money(sum(cat_totals.values())),
        'role_sum': money(sum(role_totals.values())),
        'sample_202701_tmall_diaper_gmv': money(sample['gmv']),
        'max_funnel_diff': round(max(abs(float(r['diff'])) for r in funnel_rows), 10),
    },
}
with open(os.path.join(HERE, 'stats.json'), 'w', encoding='utf-8') as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print('generated attachments=5 deliverable=1 detail_rows=360 stats.json')
print('target_sum', sum(r['gmv'] for r in detail_rows), 'feasibility', status_counts)
