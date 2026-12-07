#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby FY2026预算勾稽检查任务数据生成器
任务：7705057535086300991 年度预算与滚动预测工作流 > 检查预算勾稽关系
基准日：2025-11-01；对象=财务部提交的FY2026经营预算包（含6处埋错）

提交包=FY2026预算模型（与任务2同宇宙）+植入错误：
  E1 附件01 DTC Q3收入 +30,000（行向/季度合计勾稽失败）
  E2 附件01 TM占比 12.00%（正确12.79%，占比合计失败）
  E3 附件02 Q2期间费用 +10,000（P&L行向/列向勾稽失败）
  E4 附件02 全年所得税 +20,000（P&L行向/列向勾稽失败）
  E5 附件03 广告营销 920,000（正确900,000，费用合计/费率勾稽失败）
  E6 附件03 海外运营中心编制 54（正确44，编制/人力勾稽失败）

生成：
  attachments/附件01_预算提交包-收入预算表.xlsx
  attachments/附件02_预算提交包-损益预算表.xlsx
  attachments/附件03_预算提交包-费用与编制预算表.xlsx
  attachments/附件04_预算勾稽校验规则CK-01~10.xlsx
  attachments/附件05_预算口径与参数说明.xlsx
  deliverables/FY2026预算勾稽检查报告.xlsx
  tmp/derived.json（含全部CK校验计算结果）
"""
import json, sys
from pathlib import Path
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave92_common as W
import openpyxl

ROOT = Path('/Users/pray/project/xpert/answers/7705057535086300991')
ATT, DEL, TMP = ROOT/'attachments', ROOT/'deliverables', ROOT/'tmp'
M = W.FY26_MODEL
CH_ORDER = W.CH_ORDER
QS = ('Q1', 'Q2', 'Q3', 'Q4')

# ============ 提交包数据（含错误） ============
# 附件01 收入预算：渠道×季度+年度+占比；合计行=显示值自动加总
INC = {ch: dict(zip(QS, [M['ch_q'][ch][q] for q in QS])) for ch in CH_ORDER}
INC['DTC']['Q3'] = W.r2(INC['DTC']['Q3'] + 30000)          # E1
INC_ANN = {ch: M['ch_annual'][ch] for ch in CH_ORDER}       # 年度列正确
SHARE = {ch: W.r2(INC_ANN[ch] / 12000000 * 100) for ch in CH_ORDER}
SHARE['TM'] = 12.00                                          # E2（正确12.79）
INC_TOTAL = {q: W.r2(sum(INC[ch][q] for ch in CH_ORDER)) for q in QS}
INC_TOTAL['annual'] = W.r2(sum(INC_ANN.values()))

# 附件02 损益预算：季度+全年
PNL_Q = {q: dict(M['q_pnl'][q]) for q in QS}
PNL_Q['Q2']['opex'] = W.r2(PNL_Q['Q2']['opex'] + 10000)      # E3
PNL_A = dict(rev=M['rev_total'], cogs=M['cogs'], gross=M['gross'],
             opex=M['opex_total'], op=M['op'], tax=W.r2(M['tax'] + 20000), net=M['net'])  # E4

# 附件03 费用与编制
EXP = dict(M['opex_items'])
EXP['广告营销'] = W.r2(EXP['广告营销'] + 20000)               # E5
EXP_TOTAL = W.r2(sum(EXP.values()))
HC = dict(W.FY26_HEADCOUNT)
HC['海外运营中心'] = 54                                       # E6（正确44）
HC_TOTAL = sum(HC.values())

# ============ CK校验计算 ============
checks = []
def add(cid, name, formula, results, tol_desc, severity='高'):
    checks.append(dict(id=cid, name=name, formula=formula, results=results,
                       tol=tol_desc, severity=severity))

# CK-01 渠道行向勾稽
r01 = []
for ch in CH_ORDER:
    qsum = W.r2(sum(INC[ch][q] for q in QS))
    diff = W.r2(qsum - INC_ANN[ch])
    r01.append(dict(channel=ch, qsum=qsum, annual=INC_ANN[ch], diff=diff,
                    verdict='通过' if abs(diff) <= 1 else '不通过'))
add('CK-01', '渠道行向勾稽（季度加总=年度）', 'Q1+Q2+Q3+Q4=年度列，容差±1.00', r01, '±1.00 USD')

# CK-02 列向勾稽（合计行=Σ渠道）
r02 = []
for q in QS + ('annual',):
    col_sum = W.r2(sum(INC[ch][q] if q != 'annual' else INC_ANN[ch] for ch in CH_ORDER))
    total = INC_TOTAL[q]
    diff = W.r2(total - col_sum)
    r02.append(dict(column=q, col_sum=col_sum, total_row=total, diff=diff,
                    verdict='通过' if abs(diff) <= 1 else '不通过'))
add('CK-02', '列向勾稽（合计行=渠道列加总）', '合计行各列=Σ渠道行各列，容差±1.00', r02, '±1.00 USD')

# CK-03 季度合计勾稽（合计行Q1-Q4加总=年度）
q_sum_total = W.r2(sum(INC_TOTAL[q] for q in QS))
d03 = W.r2(q_sum_total - INC_TOTAL['annual'])
add('CK-03', '季度合计勾稽', 'Σ(Q1..Q4合计行)=年度合计行，容差±1.00',
    [dict(item='季度合计vs年度', q_sum=q_sum_total, annual=INC_TOTAL['annual'], diff=d03,
          verdict='通过' if abs(d03) <= 1 else '不通过')], '±1.00 USD')

# CK-04 年度目标勾稽
s_ch_ann = W.r2(sum(INC_ANN.values()))
d04a = W.r2(s_ch_ann - 12000000); d04b = W.r2(INC_TOTAL['annual'] - 12000000)
add('CK-04', '年度目标勾稽（收入=12M）', 'Σ渠道年度=12,000,000且合计行年度=12,000,000，容差±1.00',
    [dict(item='渠道年度合计', value=s_ch_ann, target=12000000, diff=d04a,
          verdict='通过' if abs(d04a) <= 1 else '不通过'),
     dict(item='合计行年度', value=INC_TOTAL['annual'], target=12000000, diff=d04b,
          verdict='通过' if abs(d04b) <= 1 else '不通过')], '±1.00 USD')

# CK-05 占比合计
share_sum = W.r2(sum(SHARE.values()) * 100) / 100
d05 = W.r2(share_sum - 100)
add('CK-05', '渠道占比合计勾稽', 'Σ占比%=100%，容差±0.5pct',
    [dict(item='占比合计', value=share_sum, target=100.0, diff=d05,
          verdict='通过' if abs(d05) <= 0.5 else '不通过')], '±0.5pct')

# CK-06 P&L行向勾稽
r06 = []
for q in QS + ('全年',):
    p = PNL_Q[q] if q != '全年' else PNL_A
    # 毛利=收入-COGS
    d_gross = W.r2(p['gross'] - (p['rev'] - p['cogs']))
    r06.append(dict(row=q, item='毛利=收入-COGS', expected=W.r2(p['rev'] - p['cogs']),
                    actual=p['gross'], diff=d_gross,
                    verdict='通过' if abs(d_gross) <= 1 else '不通过'))
    # 营业利润=毛利-期间费用
    d_op = W.r2(p['op'] - (p['gross'] - p['opex']))
    r06.append(dict(row=q, item='营业利润=毛利-期间费用', expected=W.r2(p['gross'] - p['opex']),
                    actual=p['op'], diff=d_op,
                    verdict='通过' if abs(d_op) <= 1 else '不通过'))
    # 所得税=营业利润×15%
    d_tax = W.r2(p['tax'] - p['op'] * 0.15)
    r06.append(dict(row=q, item='所得税=营业利润×15%', expected=W.r2(p['op'] * 0.15),
                    actual=p['tax'], diff=d_tax,
                    verdict='通过' if abs(d_tax) <= 1 else '不通过'))
    # 净利润=营业利润-所得税
    d_net = W.r2(p['net'] - (p['op'] - p['tax']))
    r06.append(dict(row=q, item='净利润=营业利润-所得税', expected=W.r2(p['op'] - p['tax']),
                    actual=p['net'], diff=d_net,
                    verdict='通过' if abs(d_net) <= 1 else '不通过'))
add('CK-06', '损益行向勾稽', '毛利=收入-COGS；营业利润=毛利-期间费用；所得税=营业利润×15%；净利润=营业利润-所得税，容差±1.00', r06, '±1.00 USD')

# CK-07 P&L列向勾稽
r07 = []
for f in ('rev', 'cogs', 'gross', 'opex', 'op', 'tax', 'net'):
    qsum = W.r2(sum(PNL_Q[q][f] for q in QS))
    ann = PNL_A[f]
    diff = W.r2(qsum - ann)
    r07.append(dict(line=f, q_sum=qsum, annual=ann, diff=diff,
                    verdict='通过' if abs(diff) <= 1 else '不通过'))
add('CK-07', '损益列向勾稽（季度加总=全年）', 'ΣQ1-Q4=全年，逐损益行，容差±1.00', r07, '±1.00 USD')

# CK-08 费用明细勾稽
exp_sum = EXP_TOTAL
d08a = W.r2(exp_sum - PNL_A['opex'])
rate_checks = []
for name, rate in [('广告营销', 0.075), ('平台运营', 0.020), ('研发投入', 0.012), ('其他费用', 0.0113)]:
    exp_val = EXP[name]
    expected = W.r2(PNL_A['rev'] * rate)
    diff = W.r2(exp_val - expected)
    rate_checks.append(dict(item=name, actual=exp_val, expected=expected, rate=rate,
                            diff=diff, verdict='通过' if abs(diff) <= 500 else '不通过'))
add('CK-08', '费用明细勾稽', '费用项合计=P&L期间费用；广告=收入×7.5%/平台=×2.0%/研发=×1.2%/其他=×1.13%，容差±500',
    [dict(item='费用项合计vs P&L期间费用', exp_sum=exp_sum, pnl_opex=PNL_A['opex'], diff=d08a,
          verdict='通过' if abs(d08a) <= 500 else '不通过')] + rate_checks, '±500 USD / 费率±0.05pct')

# CK-09 人力成本勾稽
labor_stated = EXP['人力薪酬']
labor_expected = W.r2(HC_TOTAL * 1450 * 12 + 50 * 1800 * 3)
d09 = W.r2(labor_stated - labor_expected)
add('CK-09', '人力成本勾稽', '人力薪酬=Σ编制×1450×12+外包50×1800×3，容差±100',
    [dict(item='人力薪酬', stated=labor_stated, expected=labor_expected, diff=d09,
          verdict='通过' if abs(d09) <= 100 else '不通过')], '±100 USD')

# CK-10 编制勾稽
hc_diff = HC_TOTAL - 140
add('CK-10', '编制勾稽（年末=140人）', 'Σ部门编制=140（年末时点），外包不计编制',
    [dict(item='编制合计', value=HC_TOTAL, target=140, diff=hc_diff,
          verdict='通过' if hc_diff == 0 else '不通过')], '±0人')

n_fail = sum(1 for c in checks for r in c['results'] if r['verdict'] == '不通过')
n_checks = sum(len(c['results']) for c in checks)
check_summary = [dict(id=c['id'], name=c['name'], n=len(c['results']),
                      fails=sum(1 for r in c['results'] if r['verdict'] == '不通过')) for c in checks]

# ============ 附件01 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '收入预算'
rows = []
for ch in CH_ORDER:
    rows.append([ch, W.CH_NAME[ch]] + [INC[ch][q] for q in QS] + [INC_ANN[ch], SHARE[ch]])
rows.append(['合计', '—'] + [INC_TOTAL[q] for q in QS] + [INC_TOTAL['annual'], W.r2(sum(SHARE.values()) * 100) / 100])
W.style_sheet(ws, ['渠道编码', '渠道名称', 'Q1(USD)', 'Q2(USD)', 'Q3(USD)', 'Q4(USD)', '年度(USD)', '占比%'],
    rows, [10, 26, 13, 13, 13, 13, 14, 10],
    '棉朵BloomBaby · FY2026预算提交包-分渠道季度收入预算（提交稿v0.9，待审）',
    notes=['口径：确认收入口径USD；占比=渠道年度÷12,000,000目标收入；合计行=Σ渠道。提交稿未经财务勾稽复核。'])
wb.save(ATT/'附件01_预算提交包-收入预算表.xlsx')

# ============ 附件02 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '季度损益'
rows = []
for q in QS:
    p = PNL_Q[q]
    rows.append([q, p['rev'], p['cogs'], p['gross'], p['opex'], p['op'], p['tax'], p['net'],
                 W.r2(p['gross'] / p['rev'] * 100), W.r2(p['net'] / p['rev'] * 100)])
rows.append(['全年', PNL_A['rev'], PNL_A['cogs'], PNL_A['gross'], PNL_A['opex'], PNL_A['op'],
             PNL_A['tax'], PNL_A['net'], W.r2(PNL_A['gross'] / PNL_A['rev'] * 100),
             W.r2(PNL_A['net'] / PNL_A['rev'] * 100)])
W.style_sheet(ws, ['季度', '确认收入(USD)', '营业成本(USD)', '毛利(USD)', '期间费用(USD)', '营业利润(USD)', '所得税(USD)', '净利润(USD)', '毛利率%', '净利率%'],
    rows, [8, 14, 14, 14, 14, 14, 12, 14, 10, 10],
    '棉朵BloomBaby · FY2026预算提交包-季度损益预算',
    notes=['口径：季度=自然季度；毛利率=毛利÷收入、净利率=净利÷收入；所得税=营业利润×15%；全年=ΣQ1-Q4。'])
wb.save(ATT/'附件02_预算提交包-损益预算表.xlsx')

# ============ 附件03 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '费用明细'
erows = [[k, EXP[k]] for k in ('人力薪酬', '广告营销', '平台运营', '研发投入', '其他费用')]
erows.append(['合计', EXP_TOTAL])
W.style_sheet(ws, ['费用项', 'FY2026预算(USD)'], erows, [16, 18],
    '棉朵BloomBaby · FY2026预算提交包-期间费用明细',
    notes=['口径：人力薪酬=编制驱动；广告/平台/研发/其他=确认收入×费率；合计=Σ费用项。'])
ws2 = wb.create_sheet('编制计划')
hrows = [[d, HC[d]] for d in W.FY26_HEADCOUNT]
hrows.append(['合计', HC_TOTAL])
hrows.append(['2025年末编制', 120])
hrows.append(['净增', HC_TOTAL - 120])
W.style_sheet(ws2, ['部门', 'FY2026年末编制(人)'], hrows, [20, 18],
    '棉朵BloomBaby · FY2026预算提交包-部门编制计划',
    notes=['口径：年末时点编制；Q4外包客服50人为临时用工不计入编制。'])
wb.save(ATT/'附件03_预算提交包-费用与编制预算表.xlsx')

# ============ 附件04 校验规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '勾稽校验规则'
rules = [
    ('CK-01', '渠道行向勾稽', '收入预算表：每渠道 Q1+Q2+Q3+Q4=年度列', '±1.00 USD', '高'),
    ('CK-02', '列向勾稽', '收入预算表：合计行各列=Σ渠道行各列（Q1-Q4+年度）', '±1.00 USD', '高'),
    ('CK-03', '季度合计勾稽', '收入预算表：Σ(合计行Q1..Q4)=合计行年度', '±1.00 USD', '高'),
    ('CK-04', '年度目标勾稽', '收入预算表：Σ渠道年度=12,000,000且合计行年度=12,000,000', '±1.00 USD', '高'),
    ('CK-05', '渠道占比合计', '收入预算表：Σ占比%=100%', '±0.5pct', '中'),
    ('CK-06', '损益行向勾稽', '损益表每行：毛利=收入-COGS；营业利润=毛利-期间费用；所得税=营业利润×15%；净利润=营业利润-所得税', '±1.00 USD', '高'),
    ('CK-07', '损益列向勾稽', '损益表：ΣQ1-Q4=全年，逐损益行（收入/COGS/毛利/期间费用/营业利润/所得税/净利润）', '±1.00 USD', '高'),
    ('CK-08', '费用明细勾稽', '费用项合计=P&L期间费用；广告=收入×7.5%、平台=×2.0%、研发=×1.2%、其他=×1.13%', '±500 USD / 费率±0.05pct', '高'),
    ('CK-09', '人力成本勾稽', '人力薪酬=Σ部门编制×1450×12+外包50×1800×3', '±100 USD', '高'),
    ('CK-10', '编制勾稽', 'Σ部门编制=140（年末时点）；外包不计编制', '±0人', '高'),
]
W.style_sheet(ws, ['规则编号', '规则名称', '校验公式', '容差', '严重级'], [list(r) for r in rules],
    [10, 16, 80, 18, 10],
    '棉朵BloomBaby · FY2026预算勾稽校验规则（CK-01~10）',
    notes=['容差内视为通过；金额容差±1.00（舍入误差）、占比±0.5pct、编制±0人；规则按编号逐条执行并记录差异额。'])
wb.save(ATT/'附件04_预算勾稽校验规则CK-01~10.xlsx')

# ============ 附件05 口径与参数 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '口径定义'
W.style_sheet(ws, ['术语', '定义'], [
    ['确认收入', '渠道GMV扣除退款与平台佣金/履约费后净额，统一USD列示'],
    ['季度', '自然季度：Q1=1-3月/Q2=4-6月/Q3=7-9月/Q4=10-12月'],
    ['FY2026预算', '2026年度经营预算编制结果，收入目标=12,000,000 USD（董事会2025-10-28批准）'],
    ['勾稽', '表内行列加总、跨表引用、比率还原三类一致性校验'],
    ['容差', '金额±1.00视为通过（四舍五入误差）；占比±0.5pct；编制±0人'],
    ['外包客服', 'Q4大促临时用工50人×3个月，计入期间费用不计入编制'],
], [14, 80], '预算勾稽口径定义', notes=None)
ws2 = wb.create_sheet('参数表')
W.style_sheet(ws2, ['参数项', '数值', '适用规则'], [
    ['年度收入目标(USD)', 12000000, 'CK-04'],
    ['广告费率', 0.075, 'CK-08'],
    ['平台运营费率', 0.020, 'CK-08'],
    ['研发费率', 0.012, 'CK-08'],
    ['其他费用率', 0.0113, 'CK-08'],
    ['所得税率', 0.15, 'CK-06'],
    ['月均人力成本(USD/人)', 1450, 'CK-09'],
    ['外包人月成本(USD)', 1800, 'CK-09'],
    ['外包人数/月数', '50人×3月', 'CK-09/CK-10'],
    ['年末编制目标(人)', 140, 'CK-10'],
], [20, 14, 10], '预算参数表（FY2026）', notes=None)
wb.save(ATT/'附件05_预算口径与参数说明.xlsx')

# ============ derived.json ============
out = {
    'submission': {'inc': INC, 'inc_ann': INC_ANN, 'share': SHARE,
                   'inc_total': INC_TOTAL, 'pnl_q': PNL_Q, 'pnl_a': PNL_A,
                   'exp': EXP, 'exp_total': EXP_TOTAL, 'hc': HC, 'hc_total': HC_TOTAL},
    'checks': checks, 'check_summary': check_summary,
    'n_checks': n_checks, 'n_fail': n_fail,
    'clean_model': {'ch_annual': M['ch_annual'], 'ch_q': M['ch_q'], 'q_tot': M['q_tot'],
                    'q_pnl': M['q_pnl'], 'cogs': M['cogs'], 'gross': M['gross'],
                    'opex_items': M['opex_items'], 'opex_total': M['opex_total'],
                    'op': M['op'], 'tax': M['tax'], 'net': M['net'], 'nm': M['nm']},
    'errors': {'E1': 'DTC Q3 +30,000', 'E2': 'TM占比12.00%(正确12.79%)',
               'E3': 'Q2期间费用+10,000', 'E4': '全年所得税+20,000',
               'E5': '广告营销920,000(正确900,000)', 'E6': '海外运营中心54人(正确44)'},
}
json.dump(out, open(TMP/'derived.json', 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 交付物 勾稽检查报告 ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '勾稽检查总览'
overview = []
for c in checks:
    fails = [r for r in c['results'] if r['verdict'] == '不通过']
    overview.append([c['id'], c['name'], len(c['results']), len(fails),
                     '通过' if not fails else '不通过', c['severity']])
W.style_sheet(w, ['规则编号', '规则名称', '校验项数', '不通过项数', '结论', '严重级'],
    overview, [10, 30, 10, 12, 10, 10],
    '棉朵BloomBaby · FY2026预算勾稽检查报告-检查总览（基准日2025-11-01）',
    notes=['口径：按附件04 CK-01~10逐条执行；容差内视为通过；不通过项须给出差异额与根因定位。'])

w = wbk.create_sheet('差异明细')
drows = []
for c in checks:
    for r in c['results']:
        if r['verdict'] == '不通过':
            label = r.get('channel') or r.get('column') or r.get('row') or r.get('line') or r.get('item') or ''
            drows.append([c['id'], c['name'], label, r.get('diff'), r.get('expected', r.get('q_sum', r.get('value', ''))),
                          r.get('actual', r.get('annual', r.get('total_row', '')))])
W.style_sheet(w, ['规则编号', '规则名称', '差异位置', '差异额', '应为值', '实际值'],
    drows, [10, 26, 24, 14, 16, 16],
    '勾稽差异明细（不通过项）',
    notes=['差异额=实际-应为；正值=实际偏高、负值=实际偏低；根因定位见根因分析表。'])

w = wbk.create_sheet('根因分析')
W.style_sheet(w, ['根因编号', '关联规则', '差异描述', '根因判断', '建议处理'], [
    ['R1', 'CK-01/CK-03', 'DTC Q3收入列示498,659.30，季度加总1,904,637.19≠年度1,874,637.19（+30,000）；季度合计12,030,000≠年度12,000,000',
     'DTC Q3单元格录入错误（疑似30,000手误），正确值应为468,659.30', '更正DTC Q3为468,659.30，复核季度合计=12,000,000'],
    ['R2', 'CK-05', '渠道占比合计99.21%≠100%（-0.79pct）',
     'TM占比列示12.00%，正确应为12.79%（1,534,528.42÷12,000,000）', '更正TM占比为12.79%，复核Σ占比=100%'],
    ['R3', 'CK-06/CK-07', 'Q2营业利润列示404,401.90，毛利-期间费用=394,401.90（差10,000）；期间费用列向加总4,135,600≠全年4,125,600',
     'Q2期间费用列示957,377.23，正确应为947,377.23（+10,000录入错误）', '更正Q2期间费用为947,377.23，复核营业利润=394,401.90'],
    ['R4', 'CK-06/CK-07', '全年所得税列示253,296.02≠营业利润×15%=233,296.02（+20,000）；净利润勾稽差20,000；所得税列向加总233,296.03≠全年',
     '全年所得税列示253,296.02，正确应为233,296.02（+20,000录入错误）', '更正全年所得税为233,296.02，复核净利润=1,322,010.78'],
    ['R5', 'CK-08', '费用项合计4,145,600≠P&L期间费用4,125,600（+20,000）；广告营销920,000对应费率7.67%≠7.5%',
     '广告营销费用列示920,000，正确应为900,000（+20,000录入错误）', '更正广告营销为900,000，复核费用合计=4,125,600'],
    ['R6', 'CK-09/CK-10', '编制合计150≠140（+10人）；人力薪酬2,706,000≠编制推导2,880,000（-174,000）',
     '海外运营中心编制列示54人，正确应为44人（+10人录入错误）', '更正海外运营中心为44人，复核编制合计=140、人力薪酬=2,706,000'],
], [10, 14, 60, 50, 50],
    '勾稽差异根因分析（6项根因）',
    notes=['根因=提交包数据录入/计算错误；每项根因对应一处更正，复核后全部CK应通过。'])

w = wbk.create_sheet('复核结论')
W.style_sheet(w, ['项目', '内容'], [
    ['检查范围', '附件01收入预算/附件02损益预算/附件03费用与编制，按CK-01~10执行'],
    ['检查结果', f'共{n_checks}个校验项，{n_fail}项不通过，涉及{len(check_summary)}条规则中的{sum(1 for c in check_summary if c["fails"]>0)}条'],
    ['不通过规则', '、'.join(c['id'] for c in check_summary if c['fails'] > 0)],
    ['通过规则', '、'.join(c['id'] for c in check_summary if c['fails'] == 0)],
    ['根因数', '6项录入错误（详见根因分析表）'],
    ['处理建议', '退回财务部更正6处数据后重新提交勾稽复核；更正项均为单元格级录入错误，非口径性问题'],
    ['复核人', '财务共享中心-预算组'],
    ['复核日期', '2025-11-01'],
], [14, 80], '勾稽检查复核结论', notes=None)
wbk.save(DEL/'FY2026预算勾稽检查报告.xlsx')
print(f'task3 done; checks={n_checks} fails={n_fail}')
for c in check_summary:
    print(' ', c['id'], c['name'], 'fails=', c['fails'], '/', c['n'])
