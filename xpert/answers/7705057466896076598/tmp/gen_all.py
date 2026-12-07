#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057466896076598 · 本地补贴与活动工作流/监控补贴预算消耗
场景：双11补贴包 SUB-2025-1111（2025-11-08~11-21，14天），快照2025-11-15 23:59，
已过8天（时间进度57.1%）。按MB-01~MB-06规则监控6市场品牌实付预算消耗与产出。
产出：attachments 5份 + deliverables 1份 + tmp/spec.json + answer.json + prompt.txt
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave43_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705057466896076598'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp'); INP = os.path.join(BASE, 'attempt_input')
for d in (ATT, DEL, TMP, INP):
    os.makedirs(d, exist_ok=True)

# ============ 场景常量 ============
CAMPAIGN = 'SUB-2025-1111'
WIN_START = '2025-11-08'; WIN_END = '2025-11-21'
SNAP = '2025-11-15'
DATES = ['2025-11-08', '2025-11-09', '2025-11-10', '2025-11-11',
         '2025-11-12', '2025-11-13', '2025-11-14', '2025-11-15']
ELAPSED = 8; TOTAL_DAYS = 14
TIME_PROG = ELAPSED / TOTAL_DAYS  # 57.14%
NODES = {'2025-11-08', '2025-11-11'} | {f'2025-11-{d:02d}' for d in range(15, 19)} | {'2025-11-21'}

BUDGET = {'AMZ-US': 120000.0, 'AMZ-DE': 70000.0, 'AMZ-UK': 55000.0,
          'TT-US': 85000.0, 'TT-UK': 45000.0, 'ML-MX': 45000.0}
SHARE = {'AMZ-US': 0.30, 'AMZ-DE': 0.25, 'AMZ-UK': 0.25,
         'TT-US': 0.35, 'TT-UK': 0.35, 'ML-MX': 0.10}
BURN = {  # 品牌实付USD/日（设计值，引擎口径）
    'AMZ-US': [7800, 8200, 9100, 8800, 7900, 8400, 8600, 7200],
    'AMZ-DE': [5600, 5900, 6400, 6100, 6600, 6800, 7200, 7600],
    'AMZ-UK': [3400, 3600, 3900, 3600, 3800, 3700, 4000, 3800],
    'TT-US':  [5600, 6000, 7500, 7800, 6500, 6300, 13200, 9200],
    'TT-UK':  [2000, 2200, 2400, 2100, 2300, 2200, 2500, 2300],
    'ML-MX':  [1100, 1200, 1400, 1300, 1500, 1400, 1600, 1500],
}
BASE_GMV = {'AMZ-US': 38000, 'AMZ-DE': 22000, 'AMZ-UK': 15000,
            'TT-US': 26000, 'TT-UK': 14000, 'ML-MX': 8500}
CAMP_GMV = {
    'AMZ-US': [42000, 43500, 50500, 56000, 55200, 56500, 58000, 57100],
    'AMZ-DE': [24500, 25200, 27800, 29100, 28600, 29400, 30100, 29500],
    'AMZ-UK': [18500, 19200, 20800, 22100, 21800, 22500, 23200, 22600],
    'TT-US':  [34000, 35500, 39800, 42500, 41800, 43100, 44800, 43900],
    'TT-UK':  [17200, 17800, 19300, 20500, 20100, 20800, 21400, 20900],
    'ML-MX':  [9200, 9400, 9800, 10100, 10000, 10200, 10400, 10300],
}
MARKET_ORDER = ['AMZ-US', 'AMZ-DE', 'AMZ-UK', 'TT-US', 'TT-UK', 'ML-MX']

# ============ 引擎：逐市场监控指标 ============
def monitor():
    res = {}
    for m in MARKET_ORDER:
        daily = BURN[m]
        cum = round(sum(daily), 2)
        budget = BUDGET[m]
        prog = cum / budget
        dev_pp = (prog - TIME_PROG) * 100
        last3 = sum(daily[-3:]) / 3
        remaining = budget - cum
        days_left = remaining / last3 if last3 > 0 else 999
        # 预计耗尽日 = 快照日 + 剩余天数
        import datetime as _dt
        snap_d = _dt.date(2025, 11, 15)
        exhaust_d = snap_d + _dt.timedelta(days=days_left)
        exhaust_early = days_left < (TOTAL_DAYS - ELAPSED)  # 剩余6天
        # GMV
        gmv_days = CAMP_GMV[m]
        camp_avg = sum(gmv_days) / len(gmv_days)
        incr_total = (camp_avg - BASE_GMV[m]) * ELAPSED
        ratio = incr_total / cum if cum else 0
        orders = [round(g / 62) for g in gmv_days]
        units = [round(o * 1.12) for o in orders]
        # 规则命中
        warns = []
        if dev_pp > 30:
            warns.append(('MB-01', f'消耗进度超前{dev_pp:.1f}pp（红色阈值>30pp）', '红色'))
        elif dev_pp > 15:
            warns.append(('MB-01', f'消耗进度超前{dev_pp:.1f}pp（黄色阈值>15pp）', '黄色'))
        if dev_pp < -15:
            warns.append(('MB-03', f'消耗进度滞后{-dev_pp:.1f}pp（<-15pp）', '黄色'))
        if exhaust_early:
            warns.append(('MB-02', f'按近3日均耗{last3:,.0f}/天推算，剩余预算可支撑{days_left:.1f}天，'
                                f'预计{exhaust_d.isoformat()}前耗尽，早于活动结束日{WIN_END}', '红色'))
        # MB-04 单日异常：自第4天起，单日>前3日均值×1.5 且非大促节点
        for i in range(3, len(daily)):
            d = DATES[i]
            if d in NODES:
                continue
            prev3 = sum(daily[i - 3:i]) / 3
            if prev3 > 0 and daily[i] > prev3 * 1.5:
                warns.append(('MB-04', f'{d}单日品牌实付{daily[i]:,.0f}USD，为前3日均值{prev3:,.0f}的'
                                      f'{daily[i]/prev3:.2f}倍，且非大促节点', '黄色'))
        if ratio < 1.5:
            warns.append(('MB-05', f'增量GMV产出比{ratio:.2f}<1.5（增量GMV{incr_total:,.0f}/实付{cum:,.0f}）', '红色'))
        # 状态
        if any(w[2] == '红色' for w in warns):
            status = '红色'
        elif warns:
            status = '黄色'
        else:
            status = '绿色'
        res[m] = dict(market=m, name=W.MARKET_NAME[m], ccy=W.MARKET_CCY[m],
                      budget=budget, share=SHARE[m], daily=daily, cum=cum,
                      prog=prog, dev_pp=dev_pp, last3=last3, remaining=remaining,
                      days_left=days_left, exhaust_d=exhaust_d, exhaust_early=exhaust_early,
                      gmv_days=gmv_days, orders=orders, units=units,
                      base_gmv=BASE_GMV[m], camp_avg=camp_avg,
                      incr_total=incr_total, ratio=ratio, warns=warns, status=status)
    return res

MON = monitor()
TOTAL_BUDGET = sum(BUDGET.values())
TOTAL_CUM = sum(MON[m]['cum'] for m in MARKET_ORDER)

# ============ 附件01 补贴包预算与分担配置 ============
wb = Workbook(); ws = wb.active; ws.title = '市场预算配置'
W.style_sheet(ws,
    ['市场代码', '市场名称', '结算币种', '品牌实付预算(USD)', '平台分担比例', '品牌实付占比',
     '补贴形式', '活动窗口'],
    [[m, W.MARKET_NAME[m], W.MARKET_CCY[m], BUDGET[m], SHARE[m],
      round(BUDGET[m] / TOTAL_BUDGET, 4),
      '平台券+跨店满减+品牌折扣码', f'{WIN_START}~{WIN_END}'] for m in MARKET_ORDER],
    [10, 16, 10, 16, 12, 12, 26, 22],
    f'棉朵BloomBaby · {CAMPAIGN} 双11补贴包预算配置（快照{SNAP}）',
    notes=['预算口径：品牌实付=消费者侧补贴总额×(1-平台分担比例)，全部折算USD（2025-10均值汇率）。',
           '平台分担比例：平台按市场政策承担补贴总额的对应比例；ML-MX分担仅10%，品牌实付成本最高。',
           '品牌实付占比=该市场预算/总预算420,000USD。',
           '本包总预算品牌实付420,000USD；活动窗口14天（11-08~11-21）；快照时点已过8天。'],
    freeze=4)
ws2 = wb.create_sheet('SKU补贴上限参考')
cap_rows = []
for sku in W.SKU_ORDER:
    e = W.SKU_ECON[sku]
    cap_rows.append([sku, e['name'], e['cat1'], e['price'], W.contrib_amount(sku),
                     W.contrib_margin(sku), W.unit_subsidy_cap(sku), W.avail_total(sku)])
W.style_sheet(ws2,
    ['SKU编码', '商品名称', '一级类目', '建议零售价(USD)', '单件贡献毛利(USD)',
     '贡献毛利率', '单件补贴上限(USD)', '可售库存合计(件)'],
    cap_rows, [10, 20, 10, 14, 16, 12, 16, 14],
    '棉朵BloomBaby · SKU补贴上限参考（单件补贴后贡献毛利率≥18%的上限，2025-10-31快照）',
    notes=['单件补贴上限=单件贡献毛利-售价×18%；本包SKU级补贴配置以此为红线，超出须降档。',
           '数据源：SKU总表.xlsx(2025-10-31)+库存快照.xlsx(2025-10-31)，可售合计不含在途。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件01_补贴包预算与分担配置.xlsx'))

# ============ 附件02 每日消耗流水 ============
wb = Workbook(); ws = wb.active; ws.title = '每日消耗'
rows = []
for i, d in enumerate(DATES):
    for m in MARKET_ORDER:
        bp = BURN[m][i]
        gross = round(bp / (1 - SHARE[m]), 2)
        plat = round(gross - bp, 2)
        rows.append([d, m, W.MARKET_NAME[m], gross, plat, bp])
W.style_sheet(ws,
    ['日期', '市场代码', '市场名称', '补贴总额(USD)', '平台承担(USD)', '品牌实付(USD)'],
    rows, [12, 10, 16, 14, 14, 14],
    f'棉朵BloomBaby · {CAMPAIGN} 每日补贴消耗流水（{DATES[0]}~{DATES[-1]}，品牌实付口径USD）',
    notes=['补贴总额=消费者侧实际补贴（平台券+满减+折扣码合计），按2025-10均值汇率折USD。',
           '平台承担=补贴总额×平台分担比例；品牌实付=补贴总额−平台承担=补贴总额×(1-分担比例)。',
           '勾稽关系：品牌实付=补贴总额×(1-平台分担比例)，可逐行复算；预算监控分母=品牌实付。',
           '本表为快照日前8天（11-08~11-15）全量流水，无缺失。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件02_每日消耗流水.xlsx'))

# ============ 附件03 活动期业绩数据 ============
wb = Workbook(); ws = wb.active; ws.title = '基线日均'
W.style_sheet(ws,
    ['市场代码', '市场名称', '基线窗口', '基线日均GMV(USD)', '基线日均订单数', '基线日均件数'],
    [[m, W.MARKET_NAME[m], '2025-10-25~2025-11-07（14天）', BASE_GMV[m],
      round(BASE_GMV[m] / 62), round(BASE_GMV[m] / 62 * 1.12)] for m in MARKET_ORDER],
    [10, 16, 24, 16, 14, 14],
    '棉朵BloomBaby · 双11前基线业绩（补贴包启动前14天日均）',
    notes=['基线=2025-10-25~11-07双11预热期14天日均GMV；订单数=GMV/62（估算客单价$62）；件数=订单数×1.12。',
           '增量GMV口径=活动期日均GMV−基线日均GMV，按已过天数（8天）折算合计。'],
    freeze=4)
ws2 = wb.create_sheet('每日GMV')
rows = []
for i, d in enumerate(DATES):
    for m in MARKET_ORDER:
        g = CAMP_GMV[m][i]
        o = round(g / 62); u = round(o * 1.12)
        rows.append([d, m, W.MARKET_NAME[m], g, o, u])
W.style_sheet(ws2,
    ['日期', '市场代码', '市场名称', 'GMV(USD)', '订单数', '件数'],
    rows, [12, 10, 16, 12, 10, 10],
    f'棉朵BloomBaby · {CAMPAIGN} 活动期每日GMV（{DATES[0]}~{DATES[-1]}）',
    notes=['GMV为结算口径USD（原币按2025-10均值汇率折算）；订单数=GMV/62估算；件数=订单数×1.12估算。',
           '活动期剩余6天（11-16~11-21）数据未到，不参与本快照监控。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件03_活动期业绩数据.xlsx'))

# ============ 附件04 监控规则与预警阈值 ============
wb = Workbook(); ws = wb.active; ws.title = '监控规则'
rules = [
    ['MB-01', '消耗进度超前预警', '消耗进度−时间进度>15pp→黄色；>30pp→红色',
     '消耗进度=累计品牌实付/市场预算；时间进度=已过天数/活动总天数（8/14=57.1%）',
     '核查补贴叠加与券异常，评估降档', '黄色/红色'],
    ['MB-02', '预计提前耗尽预警', '按近3日（11-13~11-15）日均品牌实付推算剩余预算可支撑天数<剩余活动天数（6天）',
     '耗尽日=快照日+剩余预算/近3日均耗；早于2025-11-21即命中',
     '预算追加审批或提前停投预案', '红色'],
    ['MB-03', '消耗进度滞后预警', '消耗进度−时间进度<−15pp',
     '同MB-01口径，负向偏差',
     '核查补贴力度/库存/流量，评估提额', '黄色'],
    ['MB-04', '单日消耗异常波动', '自第4天起，单日品牌实付>前3日均值×1.5 且当日非大促节点',
     '大促节点=11-08预热/11-11尖峰/11-15~11-18返场/11-21尾场；其余日期适用',
     '核查券叠加/异常订单/刷量嫌疑', '黄色'],
    ['MB-05', '产出效率预警', '增量GMV产出比=增量GMV合计/品牌实付合计<1.5',
     '增量GMV=(活动期日均GMV−基线日均GMV)×已过天数；产出比<1.5判低效',
     '评估SKU/人群结构，暂停低效投放', '红色'],
    ['MB-06', '预算口径核算', '品牌实付=补贴总额×(1-平台分担比例)；监控分母=品牌实付预算',
     '平台分担比例见附件01；汇率=2025-10均值',
     '口径校验，不单独预警', '—'],
]
W.style_sheet(ws,
    ['规则编号', '规则名称', '触发条件', '判定口径', '建议动作', '预警级别'],
    rules, [10, 20, 52, 46, 30, 12],
    '棉朵BloomBaby · 补贴预算消耗监控规则（MB-2025-11版，双11适用）',
    notes=['时间进度=已过天数/14；快照时点已过8天（11-08~11-15），时间进度57.1%。',
           '状态判定：红色=命中MB-02或MB-05或MB-01偏差>30pp；黄色=命中MB-01/03/04任一；绿色=无命中。',
           '预警可多规则同时命中；处置优先级按红色>黄色执行，48h内复查。',
           '大促节点日历：11-08预热启动、11-11尖峰日、11-15~11-18返场期、11-21尾场。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件04_监控规则与预警阈值.xlsx'))

# ============ 附件05 上期补贴包对照 ============
wb = Workbook(); ws = wb.active; ws.title = '上期对照'
SUMMER_MKT = {'AMZ-US': 62000, 'AMZ-DE': 28000, 'AMZ-UK': 19000,
              'TT-US': 36000, 'TT-UK': 17000, 'ML-MX': 18000}
# 上期ROI近似：按SKU_ECON SUMMER_ROI加权（本市场SKU结构近似，用全包ROI中位数1.55估算）
rows = []
for m in MARKET_ORDER:
    roi_est = round(sorted(W.SUMMER_ROI.values())[len(W.SUMMER_ROI)//2], 2)
    rows.append([m, W.MARKET_NAME[m], 'SUB-2025-SUMMER', '2025-07-15~08-31',
                 SUMMER_MKT[m], roi_est, '中高ROI SKU为主'])
W.style_sheet(ws,
    ['市场代码', '市场名称', '补贴包', '活动窗口', '品牌实付(USD)', '包体ROI(估)', '备注'],
    rows, [10, 16, 16, 20, 14, 12, 18],
    '棉朵BloomBaby · 上期补贴包 SUB-2025-SUMMER 分市场对照（2025-09-30复盘口径）',
    notes=['上期为盛夏清仓补贴包，SKU结构以耗材/洗护为主；ROI为品牌补贴复盘系统导出口径。',
           '本表仅作量级对照：本期双11预算420,000USD为上期180,000USD的2.33倍。',
           '上期分市场实付合计180,000USD；ROI中位数1.55。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件05_上期补贴包对照.xlsx'))

# ============ deliverable ============
wb = Workbook()
ws = wb.active; ws.title = '监控总览'
ov = []
for m in MARKET_ORDER:
    r = MON[m]
    wstr = '；'.join(f"{x[0]}{x[1]}" for x in r['warns']) or '—'
    ex = r['exhaust_d'].isoformat() if r['exhaust_early'] else '不提前耗尽'
    ov.append([m, r['name'], r['budget'], r['cum'], f"{r['prog']*100:.1f}%",
               f"{TIME_PROG*100:.1f}%", f"{r['dev_pp']:+.1f}pp", r['last3'],
               r['remaining'], f"{r['days_left']:.1f}天", ex,
               f"{r['incr_total']:,.0f}", f"{r['ratio']:.2f}", r['status'], wstr])
W.style_sheet(ws,
    ['市场代码', '市场名称', '品牌实付预算(USD)', '累计实付(USD)', '消耗进度', '时间进度',
     '偏差(pp)', '近3日均耗(USD/日)', '剩余预算(USD)', '预算可支撑', '预计耗尽',
     '增量GMV(USD)', '产出比', '状态', '命中规则'],
    ov, [10, 14, 14, 13, 10, 10, 10, 14, 13, 11, 13, 14, 9, 8, 60],
    f'棉朵BloomBaby · {CAMPAIGN} 补贴预算消耗监控总览（快照{SNAP} 23:59，已过{ELAPSED}/{TOTAL_DAYS}天）',
    notes=['消耗进度=累计品牌实付/预算；时间进度=8/14=57.1%；偏差=消耗进度−时间进度。',
           '预计耗尽=快照日+剩余预算/近3日均耗；产出比=增量GMV/品牌实付，阈值1.5。',
           '状态：红色=MB-02/MB-05或MB-01>30pp；黄色=MB-01/03/04；绿色=无命中。'],
    freeze=4)
ws2 = wb.create_sheet('预警清单')
wl = []
for m in MARKET_ORDER:
    for rule, ev, lv in MON[m]['warns']:
        wl.append([m, W.MARKET_NAME[m], rule, lv, ev])
W.style_sheet(ws2, ['市场代码', '市场名称', '规则编号', '级别', '证据与判定'],
    wl, [10, 14, 10, 8, 90],
    '预警清单（按级别排序：红色优先）',
    notes=['每条预警对应附件04一条规则；证据列给出可复算数值。'], freeze=4)
ws3 = wb.create_sheet('每日消耗明细')
rows = []
for i, d in enumerate(DATES):
    for m in MARKET_ORDER:
        bp = BURN[m][i]
        gross = round(bp / (1 - SHARE[m]), 2)
        rows.append([d, m, W.MARKET_NAME[m], gross, round(gross - bp, 2), bp,
                     CAMP_GMV[m][i], MON[m]['orders'][i], MON[m]['units'][i]])
W.style_sheet(ws3,
    ['日期', '市场代码', '市场名称', '补贴总额(USD)', '平台承担(USD)', '品牌实付(USD)',
     'GMV(USD)', '订单数', '件数'],
    rows, [12, 10, 16, 14, 14, 14, 12, 10, 10],
    '每日消耗×业绩明细（11-08~11-15）', freeze=4)
ws4 = wb.create_sheet('建议动作')
acts = [
    ['AMZ-DE', '红色', 'MB-01+MB-02+MB-05',
     '①立即对高消耗SKU降档补贴率或暂停；②核查11-13~11-15连续走高是否存在券叠加/异常订单；'
     '③按近3日均耗7,200USD/天，剩余17,800USD仅够约2.5天——提交预算追加审批（建议+30,000USD）'
     '或批准11-18起停投；④产出比0.92低效，暂停低ROI SKU投放。'],
    ['TT-US', '红色', 'MB-01+MB-02+MB-04',
     '①核查11-14单日13,200USD（前3日均值1.92倍）是否券异常叠加或刷量，必要时暂停当日券；'
     '②剩余22,900USD按近3日均耗9,567USD/天仅够约2.4天，申请预算追加或11-17起降档；'
     '③产出比1.89尚可，优先保大促节点（11-15~11-18返场）投放。'],
    ['ML-MX', '红色', 'MB-03+MB-05',
     '①增量GMV仅11,400USD vs 实付11,000USD，产出比1.04——建议暂停补贴或仅保留ROI≥1.7的SKU；'
     '②平台分担仅10%，品牌实付成本最高而增量最弱，性价比倒挂；③若继续投放，单日上限建议≤1,200USD。'],
    ['TT-UK', '黄色', 'MB-03',
     '①消耗进度40.0%滞后时间进度17.1pp——核查券面额/人群覆盖/库存（拉拉裤FBA欧洲库存偏低）；'
     '②产出比2.56为全包最高，具备提额空间，建议小幅提额+10%~15%观察3天。'],
    ['AMZ-US', '绿色', '—', '消耗进度54.8%略低于时间进度，产出比1.74健康；维持节奏，11-16起关注返场期消耗曲线。'],
    ['AMZ-UK', '绿色', '—', '消耗进度54.2%略低于时间进度，产出比1.70健康；维持节奏，预算可支撑约6.6天覆盖剩余期。'],
]
W.style_sheet(ws4, ['市场代码', '状态', '命中规则', '建议动作'],
    acts, [10, 8, 18, 100],
    '分市场处置建议（按状态优先级：红→黄→绿）', freeze=4)
ws5 = wb.create_sheet('口径说明')
W.style_sheet(ws5, ['项目', '口径'],
    [['时间进度', '已过天数/活动总天数=8/14=57.1%（11-08~11-15已过，11-16~11-21剩余6天）'],
     ['消耗进度', '累计品牌实付/市场品牌实付预算；分母=附件01预算口径'],
     ['品牌实付', '补贴总额×(1-平台分担比例)；平台分担比例见附件01'],
     ['增量GMV', '(活动期日均GMV−基线日均GMV)×已过天数8天；基线=10-25~11-07日均'],
     ['产出比', '增量GMV合计/品牌实付合计；阈值1.5（附件04 MB-05）'],
     ['预计耗尽', '快照日2025-11-15+剩余预算/近3日（11-13~11-15）均耗'],
     ['大促节点', '11-08/11-11/11-15~11-18/11-21；MB-04在节点日不触发'],
     ['数据快照', '2025-11-15 23:59 UTC+8；剩余6天数据未到不参与本次监控']],
    [16, 100], '口径说明', freeze=4)
wb.save(os.path.join(DEL, '双11补贴预算消耗监控报告.xlsx'))

# ============ derived.json ============
derived = dict(
    campaign=CAMPAIGN, snap=SNAP, elapsed=ELAPSED, total_days=TOTAL_DAYS,
    time_prog=TIME_PROG, total_budget=TOTAL_BUDGET, total_cum=TOTAL_CUM,
    markets={m: {k: (v.isoformat() if k == 'exhaust_d' else v)
                 for k, v in MON[m].items() if k not in ('daily', 'gmv_days', 'orders', 'units', 'warns')}
             for m in MARKET_ORDER},
    warns={m: [{'rule': w[0], 'evidence': w[1], 'level': w[2]} for w in MON[m]['warns']]
           for m in MARKET_ORDER},
    status={m: MON[m]['status'] for m in MARKET_ORDER},
    burn=BURN, camp_gmv=CAMP_GMV, base_gmv=BASE_GMV, budget=BUDGET, share=SHARE,
    dates=DATES)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('total spend', TOTAL_CUM, '/', TOTAL_BUDGET, '=', round(TOTAL_CUM/TOTAL_BUDGET*100, 2), '%')
for m in MARKET_ORDER:
    r = MON[m]
    print(m, r['status'], f"prog={r['prog']*100:.1f}% dev={r['dev_pp']:+.1f}pp",
          f"ratio={r['ratio']:.2f} days_left={r['days_left']:.1f}",
          'exhaust', r['exhaust_d'].isoformat() if r['exhaust_early'] else '-',
          [w[0] for w in r['warns']])
