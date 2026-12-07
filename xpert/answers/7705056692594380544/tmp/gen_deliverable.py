#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056692594380544 · 交付物《黑五补贴预算消耗监控日报（截至2025-12-01）.xlsx》生成。"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave42_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056692594380544'
TMP = os.path.join(BASE, 'tmp'); DEL = os.path.join(BASE, 'deliverables')
os.makedirs(DEL, exist_ok=True)
der = json.load(open(os.path.join(TMP, 'derived.json')))
res = der['results']; DAYS = der['window']
STATUS_ORDER = {'超支预警': 0, '红色预警': 1, '黄色预警': 2, '正常': 3}

wb = Workbook()

# ============ Sheet1 监控总览 ============
ws = wb.active; ws.title = '监控总览'
rows = []
for m in sorted(W.MARKETS, key=lambda x: STATUS_ORDER[res[x]['status']]):
    r = res[m]
    rows.append([W.MARKET_NAME[m], r['budget'], r['cum_act'],
                 f"{r['rate']*100:.1f}%", f"{r['prog']*100:.1f}%",
                 f"{r['proj']:,.0f}", f"{r['proj_ratio']:.3f}",
                 f"{r['remain']:+,.0f}", r['status'], '；'.join(r['flags']) if r['flags'] else '—'])
W.style_sheet(ws,
    ['渠道市场', '预算(USD)', '累计实付(USD)', '消耗率', '计划进度', '预计结算(USD)',
     '预计/预算', '预算余额(USD)', '监控状态', '备注标记'],
    rows, [16, 12, 15, 9, 10, 14, 10, 14, 11, 24],
    '黑五补贴包SUB-2025-1124预算消耗监控总览（截至2025-12-01，已过8/9天）',
    notes=['预计结算=累计实付÷8×9（线性run-rate，MON-04）；预计/预算>1.03黄色、>1.08红色、累计>预算超支。',
           'TT-UK累计实付$16,700超预算$15,000（111.3%）触发MON-07超支预警，优先级最高。',
           'AMZ-DE预计结算$25,931超预算7.6%→黄色预警；AMZ-UK预计$20,138超预算11.9%→红色预警。',
           'ML-MX预计结算仅为预算79.3%→消化不足备注，预算闲置$4,720。'],
    freeze=4, warn_col=9,
    warn_rows={i for i, r in enumerate(rows, 1) if r[8] != '正常'})

# ============ Sheet2 每日消耗明细 ============
ws2 = wb.create_sheet('每日消耗明细')
rows = []
for m in W.MARKETS:
    r = res[m]
    for i in range(der['elapsed']):
        plan_i = der['plan'][m][i]; act_i = der['actual'][m][i]
        rows.append([W.MARKET_NAME[m], DAYS[i], i + 1, plan_i, act_i,
                     round(act_i / plan_i * 100, 1),
                     '超' if act_i > plan_i * 1.5 else '', r['status']])
W.style_sheet(ws2, ['渠道市场', '日期', '第几天', '当日计划(USD)', '当日实际(USD)',
                    '实际/计划%', '单日超耗', '市场状态'],
    rows, [16, 12, 8, 13, 13, 11, 10, 11],
    '分市场每日补贴实付消耗明细（2025-11-24~12-01）',
    notes=['TT-UK自11-30起单日消耗连续超过计划×1.5（11-30实际2,600>计划1,650×1.5=2,475；12-01实际2,700同超），触发MON-09单日超耗标记。',
           'AMZ-US全程贴合计划（累计=计划累计40,500）；TT-US略低于计划。'],
    freeze=4, warn_col=7, warn_rows={i for i, r in enumerate(rows, 1) if r[6] == '超'})

# ============ Sheet3 分SKU消耗分布 ============
ws3 = wb.create_sheet('分SKU消耗分布')
rows = []
for m in W.MARKETS:
    cum = res[m]['cum_act']
    for s in der['sku_scope']:
        v = der['sku_mkt'][f'{m}|{s}']
        rows.append([W.MARKET_NAME[m], s, W.SKU_NAME.get(s, ''), v,
                     round(v / cum * 100, 1) if cum else 0])
W.style_sheet(ws3, ['渠道市场', 'SKU编码', '商品名称', '累计实付(USD)', '占市场消耗%'],
    rows, [16, 10, 20, 14, 12],
    '分市场×SKU累计补贴消耗（截至12-01）',
    notes=['分摊口径见附件02：按SKU补贴订单权重[30/25/15/18/12]%分配，尾差入CM-50。',
           'NB-DB01+NB-DB02纸尿裤合计占各市场消耗55%，为补贴主力品类。'],
    freeze=4)

# ============ Sheet4 预警与处置建议 ============
ws4 = wb.create_sheet('预警与处置')
W.style_sheet(ws4, ['市场', '预警级别', '触发规则', '关键数据', '处置建议', '责任人', '时限'], [
    ['TikTok Shop UK', '超支预警', 'MON-07累计实付>预算',
     '累计$16,700/预算$15,000(111.3%)；预计结算$18,788(125.2%)；11-30/12-01单日超计划×1.5',
     '立即暂停TT-UK平台券新增发放，核销已产生订单；上报财务BP与王杰复核达人档期叠加', '王杰(直播组)+财务BP', '24h内'],
    ['Amazon UK', '红色预警', 'MON-06预计结算/预算>108%',
     '累计$17,900/预算$18,000(99.4%)；预计结算$20,138(111.9%)',
     '暂停CM-50/BF-150非核心SKU补贴，保留NB-DB01/NB-DB02纸尿裤主推；24h内上报', '李薇(欧洲组)', '24h内'],
    ['Amazon DE', '黄色预警', 'MON-05预计结算/预算∈(103%,108%]',
     '累计$22,950/预算$24,000(95.6%)；预计结算$25,819(107.6%)',
     '复核秒杀坑位券叠加规则，当日关注12-02最后一日消耗，必要时降档', '李薇(欧洲组)', '当日'],
    ['MercadoLibre MX', '消化不足备注', 'MON-10预计结算/预算<90%',
     '累计$11,280/预算$16,000(70.5%)；预计结算$12,690(79.3%)；预算闲置$4,720',
     '评估追加FW-80湿巾/SC-250吸管杯等高毛利SKU或下调折扣深度刺激转化', '赵敏(拉美组)', '活动结束后3日'],
    ['Amazon US / TikTok Shop US', '正常', 'MON-08预计结算/预算≤103%',
     'US预计$45,562(101.2%)、TT-US预计$26,212(100.8%)，均在容忍区间',
     '常规监控，无需干预', '陈晨/王杰', '每日巡检'],
], [14, 11, 20, 60, 60, 18, 10],
    '黑五补贴预算消耗 · 预警与处置建议（截至2025-12-01）',
    notes=['预警级别按MON-11优先级取最高：TT-UK同时触发超支+单日超耗，按超支预警处置。',
           '所有处置须在平台券有效期内执行，逾期自动核销。'], freeze=4)

# ============ Sheet5 口径说明 ============
ws5 = wb.create_sheet('口径说明')
W.style_sheet(ws5, ['项目', '说明'], [
    ['预算口径', '品牌实付USD=补贴额×(1-平台分担)；平台分担比例见附件04。'],
    ['消耗率', '累计实付/市场总预算；计划进度=累计计划/总预算（本期计划进度均=90%）。'],
    ['预计结算', '累计实付÷已过天数(8)×活动总天数(9)——线性run-rate口径(MON-04)。'],
    ['预警阈值', '预计/预算>103%黄色、>108%红色、累计实付>预算超支(最高优先)；<90%消化不足备注。'],
    ['单日超耗', '当日实际>当日计划×1.5标记(MON-09)，不改变预算状态。'],
    ['数据范围', '台账覆盖2025-11-24~12-01共8天；12-02为活动最后一日未发生。'],
    ['分SKU口径', '按补贴订单权重[30/25/15/18/12]%分摊，尾差入CM-50；非平台后台逐SKU实耗。'],
], [14, 100], '口径说明', freeze=4)
wb.save(os.path.join(DEL, '黑五补贴预算消耗监控日报（截至2025-12-01）.xlsx'))
print('saved deliverable')
