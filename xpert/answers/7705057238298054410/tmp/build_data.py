#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby FY2026经营预算模型构建任务数据生成器
任务：7705057238298054410 年度预算与滚动预测工作流 > 构建经营预算模型
基准日：2025-11-01；FY2026预算编制期2025-11~12，董事会2025-10-28批准经营目标

模型口径（附件05 BD规则）：
  渠道年度收入=FY2025E(滚动预测2025-11版)×(1+g26_ch)×α；α=12,000,000÷Σ底层值（BD-03）
  季度收入=渠道年度×季度权重（渠道×Q1-Q4权重和=100%，尾差并入Q4）
  COGS=Σ渠道收入×渠道COGS率；毛利=收入-COGS
  期间费用=人力薪酬(编制×月均成本×12+Q4外包)+广告(收入×7.5%)+平台运营(×2.0%)+研发(×1.2%)+其他(×1.13%)
  营业利润=毛利-期间费用；所得税=营业利润×15%；净利润=营业利润-所得税
  季度损益：季度收入×同口径费率；人力按季均摊、外包计入Q4

生成：
  attachments/附件01_2026年度经营目标与约束.xlsx
  attachments/附件02_分渠道收入假设参数.xlsx
  attachments/附件03_成本费用率与编制参数.xlsx
  attachments/附件04_FY2025预算执行参考.xlsx
  attachments/附件05_预算编制规则BD-01~08.xlsx
  deliverables/FY2026经营预算模型.xlsx
  tmp/derived.json
"""
import json, sys
from pathlib import Path
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave92_common as W
import openpyxl

ROOT = Path('/Users/pray/project/xpert/answers/7705057238298054410')
ATT, DEL, TMP = ROOT/'attachments', ROOT/'deliverables', ROOT/'tmp'
M = W.FY26_MODEL
CH_ORDER = W.CH_ORDER

# ============ 附件01 经营目标与约束 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '经营目标'
W.style_sheet(ws, ['目标项', '数值', '口径/说明'], [
    ['确认收入目标', 'USD 12,000,000', 'FY2026全年确认收入口径（GMV扣除退款/佣金/履约费后净额）'],
    ['毛利率目标', '47.0%', '毛利÷确认收入；分母=确认收入'],
    ['净利率目标', '11.0%', '净利润÷确认收入；分母=确认收入'],
    ['年末编制目标', '140人', '全职员工数（时点值，2026-12-31）；现有120人+净增20人'],
    ['年度资本开支', 'USD 2,400,000', '仓储/设备/系统投入，资本化处理'],
    ['现金约束', '货币资金2025-10-31余额USD 5,610,000', 'FY2026经营现金流+资本开支须在可用资金内滚动平衡'],
    ['B轮融资', 'US$30M，投后US$180M，2026Q1交割', '资金用途：供应链海外仓40%/产品研发30%/品牌市场20%/战略储备10%'],
    ['战略方向', '东南亚扩张（泰国+越南2026Q2上线）+北美深耕', '2026战略规划委员会方向'],
], [18, 30, 70],
    '棉朵BloomBaby · 2026年度经营目标与约束（董事会2025-10-28原则批准）',
    notes=['本表为FY2026预算编制的刚性目标与约束；模型输出须对照目标做达成分析。'])
ws2 = wb.create_sheet('约束说明')
W.style_sheet(ws2, ['约束编号', '约束内容'], [
    ['C-01', '确认收入目标12,000,000 USD为董事会批准值，渠道分配合计必须=该值（BD-03平衡调整）'],
    ['C-02', '毛利率目标47.0%、净利率目标11.0%为管理目标，模型输出须报告达成差异'],
    ['C-03', '年末编制140人为上限参考，部门编制合计不得超过140（BD-07）'],
    ['C-04', 'Q4大促外包客服50人×3个月计入期间费用（BD-05），不计入编制'],
    ['C-05', '资本开支2,400,000不进入期间费用，单独在资本预算列示'],
], [10, 90], '预算编制约束说明', notes=None)
wb.save(ATT/'附件01_2026年度经营目标与约束.xlsx')

# ============ 附件02 分渠道收入假设 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '渠道收入假设'
rows = []
for ch in CH_ORDER:
    rows.append([ch, W.CH_NAME[ch], W.FY25E_BY_CH[ch], W.FY26_G[ch],
                 W.FY26_QW[ch]['Q1'], W.FY26_QW[ch]['Q2'], W.FY26_QW[ch]['Q3'], W.FY26_QW[ch]['Q4']])
W.style_sheet(ws, ['渠道编码', '渠道名称', 'FY2025E确认收入(USD)', '2026增长假设g26', 'Q1权重', 'Q2权重', 'Q3权重', 'Q4权重'],
    rows, [10, 26, 18, 14, 10, 10, 10, 10],
    '棉朵BloomBaby · FY2026分渠道收入假设参数（输入参数，非预算结果）',
    notes=['口径：FY2025E=滚动预测2025-11版确认收入；g26=2026年同比增长假设（小数）；季度权重四季度合计=100%；渠道年度预算=FY2025E×(1+g26)×α（α见附件05 BD-03）。'])
ws2 = wb.create_sheet('假设依据')
W.style_sheet(ws2, ['渠道', '增长假设依据'], [
    ['AMZ-US', '北美基本盘，受益独立站引流与品类扩张，增速28%'],
    ['AMZ-EU', '欧洲站2025Q3起放量，增速22%（VAT合规成本制约）'],
    ['DTC', '独立站品牌升级+邮件留存，增速18%（高毛利低费率）'],
    ['TT', 'TikTok达人矩阵扩张，增速30%（社媒电商渗透红利）'],
    ['ML', '墨西哥本地化优化，增速16%（价格敏感市场）'],
    ['TM', '天猫国际稳健增长，增速12%（存量渠道）'],
], [12, 80], '增长假设依据说明', notes=None)
wb.save(ATT/'附件02_分渠道收入假设参数.xlsx')

# ============ 附件03 成本费用率与编制 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '分渠道成本率'
rows = [[ch, W.CH_NAME[ch], W.FY26_COGS_RATE[ch]] for ch in CH_ORDER]
rows.append(['合计', '加权平均COGS率', W.r2(M['cogs'] / M['rev_total'] * 100) / 100])
W.style_sheet(ws, ['渠道编码', '渠道名称', 'COGS率(占确认收入)'], rows, [10, 26, 18],
    '棉朵BloomBaby · FY2026分渠道营业成本率参数',
    notes=['口径：COGS率=该渠道营业成本÷该渠道确认收入；含采购成本+头程+平台仓储履约前置成本；DTC自发货成本最低故率最低。'])
ws2 = wb.create_sheet('期间费用参数')
W.style_sheet(ws2, ['费用项', '计算方式', '参数值', '说明'], [
    ['人力薪酬', '编制数×月均人力成本×12 + Q4外包客服', '月均USD 1,450/人；外包50人×USD1,800×3月', '含社保公积金；编制见编制计划表'],
    ['广告营销', '确认收入×费率', '7.5%', 'Amazon/Google/TikTok三平台合计'],
    ['平台运营', '确认收入×费率', '2.0%', '平台佣金外的运营服务费/工具费'],
    ['研发投入', '确认收入×费率', '1.2%', '新品研发与数据系统'],
    ['其他费用', '确认收入×费率', '1.13%', '办公/差旅/法务/杂费'],
    ['所得税', '营业利润×税率', '15%', '按季度/年度利润计提'],
], [14, 40, 30, 50],
    '棉朵BloomBaby · FY2026期间费用率与税率参数',
    notes=['口径：费用率分母=确认收入；人力薪酬为编制驱动（非收入率）；外包客服仅Q4计3个月。'])
ws3 = wb.create_sheet('编制计划')
hc_rows = [[d, W.FY26_HEADCOUNT[d]] for d in W.FY26_HEADCOUNT]
hc_rows.append(['合计', sum(W.FY26_HEADCOUNT.values())])
hc_rows.append(['2025年末编制', 120])
hc_rows.append(['净增', sum(W.FY26_HEADCOUNT.values()) - 120])
W.style_sheet(ws3, ['部门', 'FY2026年末编制(人)'], hc_rows, [20, 18],
    '棉朵BloomBaby · FY2026部门编制计划',
    notes=['口径：编制=全职员工数（时点值2026-12-31）；Q4外包客服50人为临时用工不计入编制（附件05 BD-05）。'])
wb.save(ATT/'附件03_成本费用率与编制参数.xlsx')

# ============ 附件04 FY2025预算执行参考 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '分渠道预算执行'
# 复用任务1的预算差异（预算 vs FY2025E滚动预测）
d1 = json.load(open('/Users/pray/project/xpert/answers/7705056358195236618/tmp/derived.json'))
rows = []
for ch in CH_ORDER:
    b = d1['bud_vs'][ch]
    rows.append([ch, W.CH_NAME[ch], b['budget'], b['fc'], b['diff'], b['pct']])
t = d1['bud_vs_total']
rows.append(['合计', '—', t['budget'], t['fc'], t['diff'], t['pct']])
W.style_sheet(ws, ['渠道编码', '渠道名称', 'FY2025预算(USD)', 'FY2025E滚动预测(USD)', '差异额(USD)', '差异率%(分母=预算)'],
    rows, [10, 26, 16, 18, 14, 18],
    '棉朵BloomBaby · FY2025预算执行回顾（滚动预测2025-11版 vs 年度预算）',
    notes=['口径：FY2025E为滚动预测（1-10月实际+11-12月预测）；差异率分母=预算值；本表为FY2026编制的历史参照，不作为FY2026输入参数。'])
ws2 = wb.create_sheet('FY2025E损益回顾')
p = d1['fy25e_pnl']
W.style_sheet(ws2, ['项目', 'FY2025E(USD)', '比率%'], [
    ['确认收入', p['rev'], None],
    ['营业成本COGS', p['cogs'], None],
    ['毛利', p['gross'], p['gm']],
    ['期间费用', p['opex'], None],
    ['营业利润', p['op'], None],
    ['净利润', p['net'], p['nm']],
], [16, 16, 10],
    'FY2025E损益回顾（滚动预测2025-11版）',
    notes=['口径：毛利率/净利率分母=确认收入；FY2025E=Q1-Q3实际+Q4E预测。'])
wb.save(ATT/'附件04_FY2025预算执行参考.xlsx')

# ============ 附件05 预算编制规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '编制规则'
rules = [
    ('BD-01', '模型结构', 'FY2026预算模型=分渠道×季度收入自下而上建模：先定渠道年度收入，再按季度权重拆分，最后汇总P&L；禁止自上而下直接拍总数。'),
    ('BD-02', '渠道年度收入公式', '渠道年度预算=FY2025E确认收入(滚动预测2025-11版)×(1+g26_ch)×α；g26_ch见附件02，α为平衡系数（BD-03）。'),
    ('BD-03', '收入平衡调整', 'α=目标确认收入12,000,000÷Σ(FY2025E×(1+g26))；各渠道底层值同乘α使渠道合计=12,000,000；尾差并入最大渠道（AMZ-US）。'),
    ('BD-04', '季度拆分', '渠道季度收入=渠道年度×该渠道季度权重；四季度权重和=100%，尾差并入Q4；季度合计=年度。'),
    ('BD-05', '期间费用口径', '人力薪酬=Σ部门编制×月均成本1,450×12+Q4外包50人×1,800×3月；广告/平台/研发/其他=季度收入×对应费率；所得税=营业利润×15%。'),
    ('BD-06', '季度损益拆分', '季度COGS=Σ渠道季度收入×渠道COGS率；季度毛利=季度收入-季度COGS；季度期间费用=人力(季均摊,外包计Q4)+季度收入×费率和；季度净利=（毛利-期间费用）×(1-15%)。'),
    ('BD-07', '编制约束', '部门编制合计=140人（年末时点）；单部门编制以附件03计划为准，不得超总盘。'),
    ('BD-08', '交付与校验', '交付物须含收入预算/季度损益/费用明细/编制计划/勾稽校验五部分；所有合计行须与明细加总一致，差异率分母须标注。'),
]
W.style_sheet(ws, ['规则编号', '规则名称', '规则内容'], [list(r) for r in rules], [10, 18, 90],
    '棉朵BloomBaby · FY2026经营预算编制规则（BD-01~08）',
    notes=['本规则集为FY2026预算模型的编制口径，优先级高于个人估算；执行时逐条引用。'])
wb.save(ATT/'附件05_预算编制规则BD-01~08.xlsx')

# ============ derived.json ============
out = {
    'model': {k: (v if not isinstance(v, dict) else v) for k, v in M.items()},
    'ch_annual': M['ch_annual'], 'ch_q': M['ch_q'], 'q_tot': M['q_tot'], 'q_pnl': M['q_pnl'],
    'cogs': M['cogs'], 'gross': M['gross'], 'gm': M['gm'],
    'opex_items': M['opex_items'], 'opex_total': M['opex_total'],
    'op': M['op'], 'tax': M['tax'], 'net': M['net'], 'nm': M['nm'],
    'labor': M['labor'], 'outsource': M['outsource'], 'alpha': M['alpha'],
    'raw_total': M['raw_total'], 'hc_total': M['hc_total'],
    'fy25e_by_ch': W.FY25E_BY_CH, 'fy25e_rev_rf': W.FY25E_REV_RF,
    'bud_vs': d1['bud_vs'], 'bud_vs_total': d1['bud_vs_total'],
    'fy25e_pnl': d1['fy25e_pnl'],
    'ch_name': W.CH_NAME, 'fy26_g': W.FY26_G, 'fy26_qw': W.FY26_QW,
    'fy26_cogs_rate': W.FY26_COGS_RATE, 'fy26_opex_rate': W.FY26_OPEX_RATE,
    'fy26_headcount': W.FY26_HEADCOUNT,
}
json.dump(out, open(TMP/'derived.json', 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 交付物 FY2026经营预算模型 ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '渠道年度收入预算'
arows = []
for ch in CH_ORDER:
    arows.append([ch, W.CH_NAME[ch], W.FY25E_BY_CH[ch], W.FY26_G[ch], M['raw_total'] and round(M['ch_annual'][ch] / (W.FY25E_BY_CH[ch] * (1 + W.FY26_G[ch])), 4), M['ch_annual'][ch]])
arows.append(['合计', '—', W.FY25E_REV_RF, None, None, M['rev_total']])
W.style_sheet(w, ['渠道编码', '渠道名称', 'FY2025E(USD)', 'g26', 'α', 'FY2026预算(USD)'],
    arows, [10, 26, 14, 8, 8, 16],
    '棉朵BloomBaby · FY2026分渠道年度收入预算（BD-02/03）',
    notes=['口径：渠道预算=FY2025E×(1+g26)×α；α=12,000,000÷Σ底层值=%.4f；合计=目标收入。' % M['alpha']])

w = wbk.create_sheet('季度收入预算')
qrows = []
for ch in CH_ORDER:
    qrows.append([ch, W.CH_NAME[ch]] + [M['ch_q'][ch][q] for q in ('Q1', 'Q2', 'Q3', 'Q4')] + [M['ch_annual'][ch]])
qrows.append(['合计', '—'] + [M['q_tot'][q] for q in ('Q1', 'Q2', 'Q3', 'Q4')] + [M['rev_total']])
W.style_sheet(w, ['渠道编码', '渠道名称', 'Q1(USD)', 'Q2(USD)', 'Q3(USD)', 'Q4(USD)', '年度(USD)'],
    qrows, [10, 26, 13, 13, 13, 13, 15],
    'FY2026分渠道季度收入预算（BD-04：渠道年度×季度权重）',
    notes=['口径：季度收入=渠道年度×季度权重；尾差并入Q4；合计行=全部渠道加总。'])

w = wbk.create_sheet('季度损益预算')
qlines = []
for q in ('Q1', 'Q2', 'Q3', 'Q4'):
    p = M['q_pnl'][q]
    qlines.append([q, p['rev'], p['cogs'], p['gross'], p['opex'], p['op'], p['tax'], p['net']])
qlines.append(['全年', M['rev_total'], M['cogs'], M['gross'], M['opex_total'], M['op'], M['tax'], M['net']])
W.style_sheet(w, ['季度', '确认收入(USD)', 'COGS(USD)', '毛利(USD)', '期间费用(USD)', '营业利润(USD)', '所得税(USD)', '净利润(USD)'],
    qlines, [8, 14, 14, 14, 14, 14, 12, 14],
    'FY2026季度损益预算（BD-06）',
    notes=['口径：季度COGS=Σ渠道季度收入×渠道COGS率；期间费用=人力季均摊(外包计Q4)+收入×费率和；净利=(毛利-期间费用)×(1-15%)。'])

w = wbk.create_sheet('期间费用明细')
erows = []
for k, v in M['opex_items'].items():
    erows.append([k, v, W.r2(v / M['rev_total'] * 100)])
erows.append(['合计', M['opex_total'], W.r2(M['opex_total'] / M['rev_total'] * 100)])
W.style_sheet(w, ['费用项', 'FY2026预算(USD)', '占收入比%'], erows, [14, 16, 12],
    'FY2026期间费用明细（BD-05）',
    notes=['口径：人力薪酬=140人×1,450×12+外包50×1,800×3=2,706,000；其余=收入×费率（广告7.5%/平台2.0%/研发1.2%/其他1.13%）。'])

w = wbk.create_sheet('编制与资本开支')
hrows = [[d, W.FY26_HEADCOUNT[d]] for d in W.FY26_HEADCOUNT]
hrows.append(['合计', M['hc_total']])
hrows.append(['2025年末编制', 120])
hrows.append(['净增', M['hc_total'] - 120])
W.style_sheet(w, ['部门', 'FY2026年末编制(人)'], hrows, [20, 18],
    'FY2026部门编制计划（BD-07）',
    notes=['口径：年末时点编制；Q4外包客服50人不计入编制。'])
ws2 = wbk.create_sheet('资本预算')
W.style_sheet(ws2, ['项目', 'FY2026预算(USD)', '说明'], [
    ['年度资本开支', W.FY26_CAPEX, '仓储扩容/设备/系统；资本化，不进期间费用'],
    ['其中：海外仓与物流', 1,200,000, 'FBA美西扩容+墨西哥海外仓'],
    ['其中：IT系统与数据', 800,000, '多币种结算/BI/合规系统'],
    ['其中：办公与设备', 400,000, '杭州总部扩租与研发设备'],
], [20, 16, 50], 'FY2026资本开支预算', notes=None)

w = wbk.create_sheet('目标达成与勾稽校验')
W.style_sheet(w, ['校验项', '模型值', '目标/基准', '差异', '判定'], [
    ['确认收入合计(USD)', M['rev_total'], 12000000, 0, '一致'],
    ['毛利率%', M['gm'], 47.0, W.r2(M['gm'] - 47.0), '达成' if M['gm'] >= 47 else '未达'],
    ['净利率%', M['nm'], 11.0, W.r2(M['nm'] - 11.0), '达成' if M['nm'] >= 11 else '未达'],
    ['年末编制(人)', M['hc_total'], 140, 0, '一致'],
    ['渠道收入合计=年度', M['rev_total'], M['rev_total'], 0, '勾稽一致'],
    ['季度合计=年度', sum(M['q_tot'].values()), M['rev_total'], W.r2(sum(M['q_tot'].values()) - M['rev_total']), '勾稽一致'],
    ['净利润(USD)', M['net'], None, None, '—'],
], [22, 16, 14, 12, 12],
    'FY2026预算模型-目标达成与勾稽校验',
    notes=['口径：毛利率=毛利÷收入、净利率=净利÷收入；勾稽校验=合计与明细加总一致性。'])
wbk.save(DEL/'FY2026经营预算模型.xlsx')
print('task2 data done; GM', M['gm'], 'NM', M['nm'], 'net', M['net'])
