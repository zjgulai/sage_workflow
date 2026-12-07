#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby FY2025滚动经营预测更新任务数据生成器
任务：7705056358195236618 年度预算与滚动预测工作流 > 更新滚动经营预测
基准日：2025-11-01（双11启动日）；财务数据截至2025-10-31，11/1-7为快照实际

滚动预测口径（附件03 RF规则）：
  1-10月=实际确认收入；11月=11/1-7快照实际 + 10月实际×(23/31)×(1+g11_ch)；
  12月=11月预测×(1+g12_ch)；FY2025E=Σ12个月；
  Q4损益=Q4收入×(COGS54%/期间费用33.5%/税率15%)；FY2025E损益=Q1-Q3实际+Q4E

生成：
  attachments/附件01_FY2025年度预算与损益基线.xlsx
  attachments/附件02_2025年1-10月实际经营数据.xlsx
  attachments/附件03_滚动预测规则与参数.xlsx
  attachments/附件04_2025年11月1-7日经营快照.xlsx
  attachments/附件05_口径与审批说明.xlsx
  deliverables/FY2025滚动经营预测更新表.xlsx
  tmp/derived.json
"""
import json, sys
from pathlib import Path
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave92_common as W
import openpyxl

ROOT = Path('/Users/pray/project/xpert/answers/7705056358195236618')
ATT, DEL, TMP = ROOT/'attachments', ROOT/'deliverables', ROOT/'tmp'

# ============ 11/1-7 快照实际（共享宇宙 wave92_common 已生成） ============
SNAP_FACTOR = W.SNAP_FACTOR
OCT_ACT = W.OCT_ACT
SNAP_117 = W.SNAP_117
ORD_OCT = {ch: [r['orders'] for r in W.MONTHLY if r['ch'] == ch and r['month'] == '2025-10'][0]
           for ch in W.CH_ORDER}
SNAP_ORDERS = {ch: max(1, round(ORD_OCT[ch] * 7 / 31 * SNAP_FACTOR[ch])) for ch in W.CH_ORDER}
SNAP_GMV = {ch: W.r2(SNAP_117[ch] / W.CHANNELS[ch]['rev_rate']) for ch in W.CH_ORDER}

# ============ 滚动预测计算 ============
FC = W.fy25_rolling_forecast(SNAP_117)
# 季度汇总
QMAP = {'Q1': ['2025-01', '2025-02', '2025-03'], 'Q2': ['2025-04', '2025-05', '2025-06'],
        'Q3': ['2025-07', '2025-08', '2025-09'], 'Q4': ['2025-10', '2025-11', '2025-12']}
Q_ACT = {q: W.r2(sum(r['rev_usd'] for r in W.MONTHLY if r['month'] in ms)) for q, ms in
         [('Q1', QMAP['Q1']), ('Q2', QMAP['Q2']), ('Q3', QMAP['Q3'])]}
Q_ACT['Q4'] = None  # Q4 = 10月实际 + 11/12预测

ch_q_fc = {}
for ch in W.CH_ORDER:
    ch_q_fc[ch] = {}
    for q, ms in QMAP.items():
        if q == 'Q4':
            ch_q_fc[ch][q] = W.r2(FC[ch]['2025-10'] + FC[ch]['2025-11'] + FC[ch]['2025-12'])
        else:
            ch_q_fc[ch][q] = W.r2(sum(FC[ch][m] for m in ms))
Q_FC = {q: W.r2(sum(ch_q_fc[ch][q] for ch in W.CH_ORDER)) for q in QMAP}
FY25E_REV = W.r2(sum(Q_FC.values()))
FY25E_BY_CH = {ch: W.r2(sum(FC[ch].values())) for ch in W.CH_ORDER}

# FY2025E 损益：Q1-Q3实际PNL + Q4E(收入×54%/33.5%/15%)
PNL_ACT = {p['q']: p for p in W.PNL if p['q'] in ('2025Q1', '2025Q2', '2025Q3')}
Q4E_REV = Q_FC['Q4']
Q4E_COGS = W.r2(Q4E_REV * W.RF_PNL['cogs_rate'])
Q4E_GROSS = W.r2(Q4E_REV - Q4E_COGS)
Q4E_OPEX = W.r2(Q4E_REV * W.RF_PNL['opex_rate'])
Q4E_OP = W.r2(Q4E_GROSS - Q4E_OPEX)
Q4E_TAX = W.r2(Q4E_OP * W.RF_PNL['tax_rate'])
Q4E_NET = W.r2(Q4E_OP - Q4E_TAX)
FY25E_PNL = dict(
    rev=FY25E_REV,
    cogs=W.r2(sum(p['cogs'] for p in PNL_ACT.values()) + Q4E_COGS),
    gross=W.r2(sum(p['gross'] for p in PNL_ACT.values()) + Q4E_GROSS),
    opex=W.r2(sum(p['opex'] for p in PNL_ACT.values()) + Q4E_OPEX),
    op=W.r2(sum(p['op'] for p in PNL_ACT.values()) + Q4E_OP),
    tax=W.r2(sum(p['op'] - p['net'] for p in PNL_ACT.values()) + Q4E_TAX),
    net=W.r2(sum(p['net'] for p in PNL_ACT.values()) + Q4E_NET),
)
FY25E_PNL['gm'] = W.r2(FY25E_PNL['gross'] / FY25E_PNL['rev'] * 100)
FY25E_PNL['nm'] = W.r2(FY25E_PNL['net'] / FY25E_PNL['rev'] * 100)

# ============ 预算差异 ============
BUD_VS = {}
for ch in W.CH_ORDER:
    bud_ch = W.FY25_BUD[ch]
    act_or_fc = FY25E_BY_CH[ch]
    BUD_VS[ch] = dict(budget=bud_ch['annual'], fc=act_or_fc,
                      diff=W.r2(act_or_fc - bud_ch['annual']),
                      pct=W.r2((act_or_fc / bud_ch['annual'] - 1) * 100))
BUD_VS_TOTAL = dict(budget=W.FY25_BUD_TOTAL['annual'], fc=FY25E_REV,
                    diff=W.r2(FY25E_REV - W.FY25_BUD_TOTAL['annual']),
                    pct=W.r2((FY25E_REV / W.FY25_BUD_TOTAL['annual'] - 1) * 100))
# 季度差异
Q_BUD_VS = {}
for q in QMAP:
    qf = Q_FC[q]
    # Q1-Q3预算=预算表季度数；Q4预算=预算表Q4
    qb = W.FY25_BUD_TOTAL[q]
    # Q1-Q3实际 vs 预算
    qa = Q_ACT[q] if q != 'Q4' else None
    Q_BUD_VS[q] = dict(budget=qb, forecast=qf,
                       act_vs_bud=(W.r2((qa / qb - 1) * 100) if qa else None),
                       fc_vs_bud=W.r2((qf / qb - 1) * 100))

# ============ 附件01 FY2025预算 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '分渠道季度收入预算'
W.style_sheet(ws,
    ['渠道编码', '渠道名称', '结算币种', 'Q1预算(USD)', 'Q2预算(USD)', 'Q3预算(USD)', 'Q4预算(USD)', '年度预算(USD)', '占年度预算比%'],
    [[ch, W.CH_NAME[ch], W.CH_CCY[ch], W.FY25_BUD[ch]['Q1'], W.FY25_BUD[ch]['Q2'],
      W.FY25_BUD[ch]['Q3'], W.FY25_BUD[ch]['Q4'], W.FY25_BUD[ch]['annual'],
      W.r2(W.FY25_BUD[ch]['annual'] / W.FY25_BUD_TOTAL['annual'] * 100)] for ch in W.CH_ORDER]
    + [['合计', '—', '—', W.FY25_BUD_TOTAL['Q1'], W.FY25_BUD_TOTAL['Q2'],
        W.FY25_BUD_TOTAL['Q3'], W.FY25_BUD_TOTAL['Q4'], W.FY25_BUD_TOTAL['annual'], 100.0]],
    [10, 26, 8, 14, 14, 14, 14, 16, 12],
    '棉朵BloomBaby · FY2025年度收入预算（2024-12-18董事会批准，确认收入口径USD）',
    notes=['口径：确认收入=渠道GMV扣除退款与平台佣金/履约费后净额（USD等值）；季度=自然季度；预算值为批准基线，不得修改。'])
ws2 = wb.create_sheet('年度损益预算')
bud_pnl = [
    ('确认收入', W.FY25_BUD_TOTAL['annual']),
    ('营业成本COGS', W.r2(W.FY25_BUD_TOTAL['annual'] * W.FY25_BUDGET_PNL['cogs_rate'])),
    ('毛利', W.r2(W.FY25_BUD_TOTAL['annual'] * (1 - W.FY25_BUDGET_PNL['cogs_rate']))),
    ('期间费用', W.r2(W.FY25_BUD_TOTAL['annual'] * W.FY25_BUDGET_PNL['opex_rate'])),
    ('营业利润', W.r2(W.FY25_BUD_TOTAL['annual'] * (1 - W.FY25_BUDGET_PNL['cogs_rate'] - W.FY25_BUDGET_PNL['opex_rate']))),
]
bud_pnl.append(('所得税(15%)', W.r2(bud_pnl[4][1] * W.FY25_BUDGET_PNL['tax_rate'])))
bud_pnl.append(('净利润', W.r2(bud_pnl[4][1] - bud_pnl[5][1])))
bud_pnl.append(('毛利率%', W.r2((1 - W.FY25_BUDGET_PNL['cogs_rate']) * 100)))
bud_pnl.append(('净利率%', W.r2(bud_pnl[6][1] / W.FY25_BUD_TOTAL['annual'] * 100)))
W.style_sheet(ws2, ['损益项目', 'FY2025预算(USD)'], [list(x) for x in bud_pnl], [24, 18],
    '棉朵BloomBaby · FY2025年度损益预算（率口径：COGS 55% / 期间费用33.5% / 所得税15%）',
    notes=['口径：毛利率=毛利÷确认收入；净利率=净利润÷确认收入；期间费用含人力/广告/平台/研发/其他。'])
wb.save(ATT/'附件01_FY2025年度预算与损益基线.xlsx')

# ============ 附件02 实际经营数据 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '分渠道月度实际'
rows = []
for ch in W.CH_ORDER:
    for m in range(1, 11):
        mo = f'2025-{m:02d}'
        r = [x for x in W.MONTHLY if x['ch'] == ch and x['month'] == mo][0]
        rows.append([ch, W.CH_NAME[ch], mo, r['ccy'], r['rev_local'], r['rev_usd'],
                     r['gmv_usd'], r['orders']])
W.style_sheet(ws, ['渠道编码', '渠道名称', '月份', '结算币种', '确认收入(原币)', '确认收入(USD)', 'GMV(USD)', '订单数'],
    rows, [10, 26, 10, 8, 14, 14, 12, 10],
    '棉朵BloomBaby · 2025年1-10月分渠道月度实际经营数据（60行=6渠道×10个月）',
    notes=['口径：确认收入(USD)=管理口径等值列；原币列保留渠道结算币种；本表为财务结账确认值，1-10月全部为实际数。'])
ws2 = wb.create_sheet('季度损益实际')
act_pnl_rows = [[p['q'], p['rev'], p['cogs'], p['gross'], p['gm'], p['opex'], p['op'], p['net'], p['nm']]
                for p in W.PNL if p['q'] in ('2025Q1', '2025Q2', '2025Q3')]
W.style_sheet(ws2, ['季度', '确认收入(USD)', '营业成本(USD)', '毛利(USD)', '毛利率%', '期间费用(USD)', '营业利润(USD)', '净利润(USD)', '净利率%'],
    act_pnl_rows, [10, 14, 14, 14, 10, 14, 14, 14, 10],
    '棉朵BloomBaby · 2025年Q1-Q3季度损益实际（2025Q4未出账）',
    notes=['口径：Q1沿用55% COGS率、Q2起54%；期间费用率33.5%；所得税15%按营业利润计提；毛利率/净利率分母=确认收入。'])
wb.save(ATT/'附件02_2025年1-10月实际经营数据.xlsx')

# ============ 附件03 滚动预测规则与参数 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '预测规则'
rules = [
    ('RF-01', '滚动预测窗口', '预测=已过月份用实际值+未过月份用预测值；本次更新基准日2025-11-01，1-10月为实际、11-12月为预测。'),
    ('RF-02', '11月预测公式', '11月预测(渠道)=11/1-7快照实际(附件04) + 10月实际确认收入×(23/31)×(1+g11_ch)；g11_ch见参数表。'),
    ('RF-03', '12月预测公式', '12月预测(渠道)=11月预测(渠道)×(1+g12_ch)；g12_ch见参数表。'),
    ('RF-04', '快照使用规则', '11/1-7快照为实际经营数据（非估算），直接计入11月预测；8-30日按RF-02推算。'),
    ('RF-05', '季度与年度汇总', '季度收入=Σ当季3个月；FY2025E=Σ1-12月全部渠道；渠道年度=Σ该渠道12个月。'),
    ('RF-06', '损益预测口径', 'Q4E损益：营业成本=Q4收入×54%、期间费用=Q4收入×33.5%、所得税=营业利润×15%；FY2025E损益=Q1-Q3实际损益+Q4E。'),
    ('RF-07', '差异分析口径', '预算差异=预测值-预算值；差异率=(预测÷预算-1)×100%，分母=预算值；百分比须标注分母。'),
    ('RF-08', '币种口径', '全部输出以USD确认收入口径列示；原币仅在附件02展示，不参与预测计算。'),
]
W.style_sheet(ws, ['规则编号', '规则名称', '规则内容'], [list(r) for r in rules], [10, 18, 90],
    '棉朵BloomBaby · FY2025滚动经营预测规则（RF-01~08）',
    notes=['本规则集为财务部2025-11-01发布的滚动预测口径，优先级高于历史估算口径；执行时逐条引用。'])
ws2 = wb.create_sheet('预测参数表')
param_rows = [['g11_ch（11月环比系数）', 'g12_ch（12月环比系数）']] + [
    [ch, W.CH_NAME[ch], W.RF_G11[ch], W.RF_G12[ch]] for ch in W.CH_ORDER]
param_rows += [[], ['Q4损益参数', 'COGS率', '期间费用率', '所得税率'],
               ['Q4E', W.RF_PNL['cogs_rate'], W.RF_PNL['opex_rate'], W.RF_PNL['tax_rate']]]
W.style_sheet(ws2, ['参数项', '渠道/项目', '数值1', '数值2'], param_rows, [26, 30, 14, 14],
    '棉朵BloomBaby · 滚动预测参数表（2025-11版）',
    notes=['g11_ch/g12_ch为分渠道环比增长系数（小数）；Q4损益参数为费率（小数）。'])
wb.save(ATT/'附件03_滚动预测规则与参数.xlsx')

# ============ 附件04 11/1-7快照 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '快照明细'
snap_rows = []
for ch in W.CH_ORDER:
    snap_rows.append([ch, W.CH_NAME[ch], W.CH_CCY[ch], SNAP_117[ch], SNAP_GMV[ch], SNAP_ORDERS[ch],
                      '2025-11-01~07', '财务日结确认值'])
W.style_sheet(ws, ['渠道编码', '渠道名称', '结算币种', '确认收入(USD)', 'GMV(USD)', '订单数', '统计区间', '数据性质'],
    snap_rows, [10, 26, 8, 14, 12, 10, 18, 14],
    '棉朵BloomBaby · 2025年11月1-7日经营快照（双11预热期）',
    notes=['口径：快照为11/1-7七天实际经营数据（非完整月）；确认收入口径同附件02；本数据为实际值，按RF-02/RF-04计入11月预测。'])
ws2 = wb.create_sheet('快照说明')
W.style_sheet(ws2, ['项目', '说明'], [
    ['统计区间', '2025-11-01至2025-11-07（含首尾共7天）'],
    ['覆盖范围', '全部6条线上渠道；不含线下门店与天猫国际线下核销'],
    ['数据来源', '各渠道后台+ERP日结，财务部11-08晨间出具'],
    ['双11节点', '双11大促期2025-11-08~11-21（BRAND_BIBLE大促日历）；快照覆盖预热+开门红首日'],
    ['使用规则', '快照直接计入11月预测（RF-04），8-30日部分按RF-02推算'],
], [14, 80], '快照口径说明', notes=None)
wb.save(ATT/'附件04_2025年11月1-7日经营快照.xlsx')

# ============ 附件05 口径与审批说明 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '预算审批记录'
W.style_sheet(ws, ['事项', '内容'], [
    ['预算名称', 'FY2025年度经营预算'],
    ['批准机构', '董事会（2024-12-18第8次会议）'],
    ['批准状态', '已批准，作为FY2025经营基线'],
    ['批准收入目标', f'USD {W.FY25_BUD_TOTAL["annual"]:,.2f}（确认收入口径）'],
    ['预算编制方法', '自下而上：分渠道季度预算→汇总年度；损益按统一费率推导'],
    ['调整规则', '预算年度内原则上不调整；滚动预测不替代预算基线，仅作经营参照'],
    ['数据截止', '财务结账数据截至2025-10-31；11月起为预测口径'],
], [18, 80], 'FY2025预算审批与口径说明', notes=None)
ws2 = wb.create_sheet('口径定义')
W.style_sheet(ws2, ['术语', '定义'], [
    ['确认收入', '渠道GMV扣除退款订单金额、平台佣金与履约服务费后的净额，统一折算USD列示'],
    ['GMV', '商品交易总额（未扣退款/佣金/履约费），与确认收入口径不同'],
    ['季度', '自然季度：Q1=1-3月/Q2=4-6月/Q3=7-9月/Q4=10-12月'],
    ['FY2025E', 'FY2025滚动预测全年数=1-10月实际+11-12月预测（RF-01）'],
    ['预测/实际标记', '交付物中须区分「实际」「预测」两类数据来源'],
    ['差异率', '(预测-预算)÷预算×100%，分母必须为预算值（RF-07）'],
], [16, 80], '指标口径定义', notes=None)
wb.save(ATT/'附件05_口径与审批说明.xlsx')

# ============ derived.json ============
out = {
    'snap117': SNAP_117, 'snap_orders': SNAP_ORDERS, 'snap_gmv': SNAP_GMV,
    'snap_factor': SNAP_FACTOR, 'oct_act': OCT_ACT, 'ord_oct': ORD_OCT,
    'forecast': FC, 'ch_q_fc': ch_q_fc, 'q_fc': Q_FC,
    'q_act': Q_ACT, 'fy25e_rev': FY25E_REV, 'fy25e_by_ch': FY25E_BY_CH,
    'fy25e_pnl': FY25E_PNL, 'q4e': dict(rev=Q4E_REV, cogs=Q4E_COGS, gross=Q4E_GROSS,
                                        opex=Q4E_OPEX, op=Q4E_OP, tax=Q4E_TAX, net=Q4E_NET),
    'bud_vs': BUD_VS, 'bud_vs_total': BUD_VS_TOTAL, 'q_bud_vs': Q_BUD_VS,
    'fy25_bud': W.FY25_BUD, 'fy25_bud_total': W.FY25_BUD_TOTAL,
    'fy25_budget_pnl': bud_pnl,
    'pnl_act_2025': {p['q']: p for p in PNL_ACT.values()},
    'ch_name': W.CH_NAME, 'ch_ccy': W.CH_CCY,
    'fy24_rev': W.W76.REV_FY24,
}
json.dump(out, open(TMP/'derived.json', 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 交付物 FY2025滚动经营预测更新表 ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '月度收入预测明细'
mrows = []
for ch in W.CH_ORDER:
    for m in range(1, 13):
        mo = f'2025-{m:02d}'
        val = FC[ch][mo]
        src = '实际' if m <= 10 else '预测'
        mrows.append([ch, W.CH_NAME[ch], mo, val, src])
W.style_sheet(w, ['渠道编码', '渠道名称', '月份', '确认收入(USD)', '数据性质'],
    mrows, [10, 26, 10, 14, 10],
    '棉朵BloomBaby · FY2025滚动经营预测-月度收入明细（2025-11版，基准日2025-11-01）',
    notes=['口径：1-10月=财务实际（附件02）；11-12月=滚动预测（RF-02/RF-03）；USD确认收入口径。'])

w = wbk.create_sheet('季度汇总')
qrows = []
for ch in W.CH_ORDER:
    qrows.append([ch, W.CH_NAME[ch]] + [ch_q_fc[ch][q] for q in ('Q1', 'Q2', 'Q3', 'Q4')] + [FY25E_BY_CH[ch]])
qrows.append(['合计', '—'] + [Q_FC[q] for q in ('Q1', 'Q2', 'Q3', 'Q4')] + [FY25E_REV])
W.style_sheet(w, ['渠道编码', '渠道名称', 'Q1(USD)', 'Q2(USD)', 'Q3(USD)', 'Q4(USD)', 'FY2025E(USD)'],
    qrows, [10, 26, 13, 13, 13, 13, 15],
    'FY2025滚动预测-季度与年度收入汇总（Q4=10月实际+11/12月预测）',
    notes=['口径：季度=自然季度；Q4含10月实际+11月预测+12月预测；合计行=全部渠道加总。'])

w = wbk.create_sheet('FY2025E损益预测')
pnl_rows = [
    ['确认收入', FY25E_PNL['rev'], FY25E_PNL['rev'] / W.FY25_BUD_TOTAL['annual'] - 1],
    ['营业成本COGS', FY25E_PNL['cogs'], None],
    ['毛利', FY25E_PNL['gross'], None],
    ['毛利率%', FY25E_PNL['gm'], None],
    ['期间费用', FY25E_PNL['opex'], None],
    ['营业利润', FY25E_PNL['op'], None],
    ['所得税', FY25E_PNL['tax'], None],
    ['净利润', FY25E_PNL['net'], None],
    ['净利率%', FY25E_PNL['nm'], None],
]
W.style_sheet(w, ['损益项目', 'FY2025E(USD)', 'vs FY2025预算(差异率)'], pnl_rows, [16, 16, 20],
    'FY2025滚动预测-全年损益预测（Q1-Q3实际+Q4E预测）',
    notes=['口径：Q4E=Q4收入×COGS54%/期间费用33.5%/税率15%（RF-06）；FY2025E=ΣQ1-Q3实际+Q4E；比率分母=确认收入。'])

w = wbk.create_sheet('预算差异分析')
drows = []
for ch in W.CH_ORDER:
    b = BUD_VS[ch]
    drows.append([ch, W.CH_NAME[ch], b['budget'], b['fc'], b['diff'], b['pct']])
drows.append(['合计', '—', BUD_VS_TOTAL['budget'], BUD_VS_TOTAL['fc'], BUD_VS_TOTAL['diff'], BUD_VS_TOTAL['pct']])
W.style_sheet(w, ['渠道编码', '渠道名称', 'FY2025预算(USD)', 'FY2025E预测(USD)', '差异额(USD)', '差异率%(分母=预算)'],
    drows, [10, 26, 16, 16, 14, 18],
    'FY2025E滚动预测 vs FY2025预算-分渠道差异',
    notes=['口径：差异=预测-预算；差异率=(预测÷预算-1)×100%，分母=预算值（RF-07）。'])

w = wbk.create_sheet('预测假设')
W.style_sheet(w, ['项目', '内容'], [
    ['基准日', '2025-11-01（双11启动日）'],
    ['数据截止', '实际数据截至2025-10-31；11/1-7为快照实际'],
    ['11月预测方法', '快照实际(1-7日)+10月实际×23/31×(1+g11_ch)'],
    ['12月预测方法', '11月预测×(1+g12_ch)'],
    ['损益预测口径', 'Q4E按54%/33.5%/15%费率；FY2025E=Q1-Q3实际+Q4E'],
    ['主要风险', '双11实际 GMV 若显著偏离快照外推，12月预测存在修正空间'],
], [16, 80], '预测假设与口径说明', notes=None)
wbk.save(DEL/'FY2025滚动经营预测更新表.xlsx')
print('task1 data done; FY25E_REV=', FY25E_REV, 'FY25E_PNL net=', FY25E_PNL['net'])
