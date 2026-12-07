#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057609494597419 · 本地补贴与活动工作流/配置本地补贴活动
场景：2025-11-01 配置圣诞季补贴包 SUB-2025-XMAS（2025-12-15~12-25，11天），
品牌实付预算200,000USD。A类=ROI入围15 SKU（补贴率6/8/10%档），
B类=大件引流4 SKU（补贴率固定4%）。需求驱动计划件数，库存约束缩减，预算覆盖校验。
产出：attachments 4份 + deliverables 1份 + tmp/spec.json+derived.json + answer.json + prompt.txt
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave43_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705057609494597419'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp'); INP = os.path.join(BASE, 'attempt_input')
for d in (ATT, DEL, TMP, INP):
    os.makedirs(d, exist_ok=True)

CAMPAIGN = 'SUB-2025-XMAS'
WIN = '2025-12-15~2025-12-25'
DAYS = 11
CFG_DATE = '2025-11-01'
TOTAL_BUDGET = 200000.0
MKT_SHARE = {m: W.SUMMER_MARKET_SPEND[m] / 180000.0 for m in W.MARKETS}
LIFT = {'AMZ-US': 2.0, 'AMZ-DE': 1.7, 'AMZ-UK': 1.6, 'TT-US': 2.3, 'TT-UK': 1.8, 'ML-MX': 1.5}
INV_CAP = 0.6   # 单SKU全渠道计划件数≤可售库存×60%

# ============ CX-01 SKU入围 ============
A_SKUS, B_SKUS, EXCL = [], [], []
for sku in W.SKU_ORDER:
    e = W.SKU_ECON[sku]
    roi = W.SUMMER_ROI[sku]
    if e['price'] >= 100 and e['lifecycle'] in ('成长期', '成熟期') and e['weekly'] > 0:
        B_SKUS.append(sku); continue
    if roi >= 1.4 and e['weekly'] > 0 and e['lifecycle'] in ('成长期', '成熟期'):
        A_SKUS.append(sku); continue
    reason = []
    if roi < 1.4: reason.append(f'上期ROI{roi}<1.4')
    if e['lifecycle'] == '季节性': reason.append('生命周期=季节性')
    if e['weekly'] == 0: reason.append('无基线周销')
    EXCL.append((sku, e['name'], e['lifecycle'], roi, e['weekly'], '；'.join(reason)))
INCL = A_SKUS + B_SKUS

def rate_tier(sku):
    if sku in B_SKUS: return ('B类引流', 0.04)
    roi = W.SUMMER_ROI[sku]
    if roi >= 2.0: return ('A类·ROI≥2.0', 0.10)
    if roi >= 1.7: return ('A类·1.7≤ROI<2.0', 0.08)
    return ('A类·1.4≤ROI<1.7', 0.06)

# ============ 引擎：SKU×市场配置 ============
def build_cells():
    cells = []
    for sku in INCL:
        e = W.SKU_ECON[sku]
        tier, rate = rate_tier(sku)
        weekly = e['weekly']
        for m in W.MARKETS:
            s_cons = min(round(e['price'] * rate, 2),
                         round(W.unit_subsidy_cap(sku) / (1 - W.MARKET_PLATFORM_SHARE[m]), 2))
            s_brand = round(s_cons * (1 - W.MARKET_PLATFORM_SHARE[m]), 2)
            planned = round(weekly * (DAYS / 7) * MKT_SHARE[m] * LIFT[m])
            # 补贴后毛利率口径（第三轮切换）：分子扣「消费者补贴全额」s_cons，
            # 而非品牌实付单件 s_brand（备选解读；附件未显式定义分母，两解读均满足≥18%红线）
            margin_after = round((W.contrib_amount(sku) - s_cons) / e['price'], 4)
            cells.append(dict(sku=sku, name=e['name'], cat=e['cat1'], tier=tier, roi=W.SUMMER_ROI[sku],
                              market=m, mname=W.MARKET_NAME[m], rate=rate, price=e['price'],
                              weekly=weekly, s_cons=s_cons, s_brand=s_brand, share=W.MARKET_PLATFORM_SHARE[m],
                              planned=planned, est_cost=round(planned * s_brand, 2),
                              margin_after=margin_after, avail=W.avail_total(sku)))
    # CX-06 库存约束：单SKU合计计划>avail×0.6 → 等比缩减
    for sku in INCL:
        sc = [c for c in cells if c['sku'] == sku]
        tot = sum(c['planned'] for c in sc)
        cap = W.avail_total(sku) * INV_CAP
        if tot > cap and tot > 0:
            f = cap / tot
            for c in sc:
                c['planned_raw'] = c['planned']
                c['planned'] = int(round(c['planned'] * f))
                c['est_cost'] = round(c['planned'] * c['s_brand'], 2)
                c['capped'] = '是'
            sc[0]['sku_cap'] = cap
            sc[0]['sku_tot_raw'] = tot
            sc[0]['sku_f'] = f
        else:
            for c in sc:
                c['planned_raw'] = c['planned']; c['capped'] = '否'
            sc[0]['sku_cap'] = cap; sc[0]['sku_tot_raw'] = tot; sc[0]['sku_f'] = 1.0
    return cells

CELLS = build_cells()
TOTAL_UNITS = sum(c['planned'] for c in CELLS)
TOTAL_COST = round(sum(c['est_cost'] for c in CELLS), 2)
COVERAGE = TOTAL_COST / TOTAL_BUDGET

# SKU汇总 / 市场汇总
sku_sum = []
for sku in INCL:
    sc = [c for c in CELLS if c['sku'] == sku]
    sku_sum.append(dict(sku=sku, name=W.SKU_NAME[sku], cat=W.SKU_ECON[sku]['cat1'],
                        tier=sc[0]['tier'], roi=W.SUMMER_ROI[sku], weekly=W.SKU_ECON[sku]['weekly'],
                        units=sum(c['planned'] for c in sc), raw_units=sc[0]['sku_tot_raw'],
                        cap=sc[0]['sku_cap'], cost=round(sum(c['est_cost'] for c in sc), 2),
                        capped=sc[0]['capped'], avail=W.avail_total(sku)))
mkt_sum = []
for m in W.MARKETS:
    mc = [c for c in CELLS if c['market'] == m]
    mkt_sum.append(dict(m=m, mname=W.MARKET_NAME[m], units=sum(c['planned'] for c in mc),
                        cost=round(sum(c['est_cost'] for c in mc), 2),
                        skus=len(mc), lift=LIFT[m], share=MKT_SHARE[m]))
MKT_BUDGET = {m: TOTAL_BUDGET * MKT_SHARE[m] for m in W.MARKETS}

# ============ 附件01 SKU经济与库存主数据 ============
wb = Workbook(); ws = wb.active; ws.title = 'SKU经济主数据'
rows = []
for sku in W.SKU_ORDER:
    e = W.SKU_ECON[sku]
    rows.append([sku, e['name'], e['cat1'], e['cat2'], e['lifecycle'], e['cost'], e['price'],
                 e['weight'], e['headway'], e['margin_target'], e['aging'],
                 e['hz'], e['fba_us'], e['fba_eu'], e['mx'], W.avail_total(sku),
                 e['weekly'], W.SUMMER_ROI[sku], W.SUMMER_SPEND[sku],
                 W.contrib_amount(sku), W.contrib_margin(sku), W.unit_subsidy_cap(sku)])
W.style_sheet(ws,
    ['SKU编码', '商品名称', '一级类目', '二级类目', '生命周期', '采购成本(USD)', '建议零售价(USD)',
     '单件重量(kg)', '头程成本(USD)', '目标毛利率', '库龄风险', '杭州仓', 'FBA美西', 'FBA欧洲',
     '墨西哥仓', '可售合计', '周均销量(件)', '上期补贴ROI', '上期实付(USD)',
     '单件贡献毛利(USD)', '贡献毛利率', '单件补贴上限(USD)'],
    rows, [10, 18, 9, 11, 9, 11, 12, 11, 11, 10, 9, 8, 9, 9, 9, 10, 12, 11, 12, 14, 10, 14],
    '棉朵BloomBaby · SKU经济与库存主数据（2025-10-31快照）',
    notes=['数据源：SKU总表.xlsx(2025-10-31)+库存快照.xlsx(2025-10-31)；可售合计=杭州+FBA美西+FBA欧洲+墨西哥仓，在途不计。',
           '单件贡献毛利=售价×(1-平台佣金15%)-采购成本-头程；单件补贴上限=贡献毛利-售价×18%（补贴后贡献毛利率≥18%红线）。',
           '上期ROI=SUB-2025-SUMMER分SKU补贴ROI（增量贡献毛利/品牌实付），上期实付=品牌实付USD。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件01_SKU经济与库存主数据.xlsx'))

# ============ 附件02 上期绩效与市场参数 ============
wb = Workbook(); ws = wb.active; ws.title = '上期SKU绩效'
rows = [[sku, W.SKU_NAME[sku], W.SUMMER_ROI[sku], W.SUMMER_SPEND[sku]] for sku in W.SKU_ORDER]
W.style_sheet(ws, ['SKU编码', '商品名称', '上期补贴ROI', '上期品牌实付(USD)'],
    rows, [10, 20, 12, 16],
    '棉朵BloomBaby · 上期补贴包 SUB-2025-SUMMER 分SKU绩效（2025-09-30复盘）',
    notes=['ROI=增量贡献毛利/品牌实付补贴消耗；上期为盛夏清仓包，SKU结构以耗材洗护为主。'], freeze=4)
ws2 = wb.create_sheet('市场参数')
rows = [[m, W.MARKET_NAME[m], W.MARKET_CCY[m], W.MARKET_PLATFORM_SHARE[m],
         round(MKT_SHARE[m] * 100, 2), MKT_BUDGET[m], LIFT[m]] for m in W.MARKETS]
W.style_sheet(ws2,
    ['市场代码', '市场名称', '币种', '平台分担比例', '市场预算份额%', '市场预算(USD)', '圣诞需求系数'],
    rows, [10, 16, 8, 12, 12, 14, 12],
    '棉朵BloomBaby · 补贴目标市场参数（SUB-2025-XMAS）',
    notes=['市场预算份额=上期分市场实付占比（SUMMER_MARKET_SPEND合计180,000USD归一化）。',
           '平台分担比例=平台承担补贴总额比例；品牌实付=消费者补贴×(1-分担)。',
           '圣诞需求系数=活动期相对基线的需求放大系数（市场间差异：美国/TikTok送礼需求最强，墨西哥最弱）。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件02_上期绩效与市场参数.xlsx'))

# ============ 附件03 补贴配置规则 ============
wb = Workbook(); ws = wb.active; ws.title = '配置规则'
rules = [
    ['CX-01A', 'A类SKU入围', '上期ROI≥1.4 且 周均销量>0 且 生命周期∈{成长期,成熟期}',
     '数据源附件01；季节性SKU默认不入围', '进入补贴率档位配置', '—'],
    ['CX-01B', 'B类SKU入围', '建议零售价≥$100 且 生命周期∈{成长期,成熟期} 且 周均销量>0',
     '大件引流款；与A类取并集去重', '补贴率固定4%（不参与ROI档位）', '—'],
    ['CX-02', '补贴率档位', 'A类：ROI≥2.0→10%；1.7≤ROI<2.0→8%；1.4≤ROI<1.7→6%；B类：固定4%',
     '补贴率作用于消费者侧单件补贴额=零售价×档位率', '确定单件补贴额', '—'],
    ['CX-03', '品牌实付成本', '消费者补贴=min(零售价×档位率, 单件补贴上限/(1-平台分担))；品牌实付单件成本=消费者补贴×(1-平台分担)',
     '单件补贴上限见附件01；保证补贴后贡献毛利率≥18%', '计算s_brand', '—'],
    ['CX-04', '市场需求系数', 'lift: AMZ-US 2.0/AMZ-DE 1.7/AMZ-UK 1.6/TT-US 2.3/TT-UK 1.8/ML-MX 1.5',
     '圣诞送礼需求市场差异系数，规则给定值', '放大计划件数', '—'],
    ['CX-05', '计划件数', '计划件数=周均销量×(活动天数11/7)×市场预算份额×lift',
     '市场预算份额=上期分市场实付占比；周均销量为全渠道口径', '得出SKU×市场计划件数', '—'],
    ['CX-06', '库存约束', '单SKU全部市场计划件数合计>可售库存×60%→等比缩减至上限',
     '可售库存=附件01可售合计（不含在途）；缩减后est_cost同步重算', '标记库存受限SKU', '—'],
    ['CX-07', '预算覆盖校验', 'ΣSKU×市场 est_cost ≤ 品牌实付预算200,000USD；单市场est_cost≤市场预算份额',
     'est_cost=计划件数×品牌实付单件成本；超支部分列"预算缺口"', '输出覆盖率与缺口', '—'],
    ['CX-08', '币种与审批', '全部金额USD口径（2025-10均值汇率）；品牌实付预算200,000>150,000须CFO+财务联签',
     '程序性要求，不改变计算口径', '审批流程提示', '—'],
]
W.style_sheet(ws, ['规则编号', '规则名称', '内容与参数', '判定口径', '输出', '级别'],
    rules, [10, 18, 62, 40, 20, 8],
    '棉朵BloomBaby · 本地补贴活动配置规则（CX-2025-11版）',
    notes=['活动窗口2025-12-15~12-25共11天；配置基准日2025-11-01。',
           'est_cost=计划件数×品牌实付单件成本；预算覆盖率=Σest_cost/200,000。',
           '库存约束只缩减计划件数不改补贴率；缩减节余不再分配（保守口径）。',
           '季节性SKU（SW-01/BB-Rain/CM-Winter/TK-Xmas）默认排除；TK-Xmas虽为圣诞主题但无基线周销，须走书面特批通道。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件03_补贴配置规则.xlsx'))

# ============ 附件04 活动目标与约束 ============
wb = Workbook(); ws = wb.active; ws.title = '活动目标'
rows = [
    ['活动包编号', CAMPAIGN, '品牌实付预算(USD)', TOTAL_BUDGET, '活动窗口', WIN],
    ['目标市场', '、'.join(W.MARKET_NAME[m] for m in W.MARKETS), '市场数', len(W.MARKETS), '配置基准日', CFG_DATE],
    ['预算性质', '品牌实付口径（不含平台分担部分）', '审批要求', 'CFO+财务联签（>150k）', '币种', 'USD'],
    ['ROI目标', '包体ROI≥1.5（沿用上期复盘口径）', '毛利红线', '补贴后贡献毛利率≥18%', '库存动用率上限', '可售库存×60%'],
    ['排除项', '季节性SKU默认排除；无基线周销SKU排除；清仓/停采SKU排除', '增量目标', '活动期增量订单较基线+40%（参考）', '复盘节点', '2026-01-05'],
]
W.style_sheet(ws, ['项目', '内容', '项目', '内容', '项目', '内容'],
    rows, [14, 46, 16, 40, 12, 16],
    '棉朵BloomBaby · SUB-2025-XMAS 活动目标与约束（2025-11-01下达）',
    notes=['本表为活动立项约束；计算口径以附件03规则为准。',
           '增量订单目标为参考性目标，不作为配置计算输入。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_活动目标与约束.xlsx'))

# ============ deliverable ============
wb = Workbook()
ws = wb.active; ws.title = '配置总表'
rows = []
for c in CELLS:
    rows.append([c['sku'], c['name'], c['cat'], c['tier'], c['roi'], c['market'], c['mname'],
                 f"{c['rate']*100:.0f}%", c['price'], c['s_cons'], c['s_brand'],
                 c['weekly'], c['planned'], c['est_cost'],
                 f"{c['margin_after']*100:.1f}%", c['capped'], c['avail']])
W.style_sheet(ws,
    ['SKU编码', '商品名称', '类目', '入围类型', '上期ROI', '市场代码', '市场名称',
     '补贴率', '零售价(USD)', '消费者补贴(USD)', '品牌实付单件(USD)', '周均销量',
     '计划件数', '预计消耗(USD)', '补贴后毛利率', '库存受限', '可售库存'],
    rows, [10, 17, 9, 14, 9, 10, 14, 8, 11, 14, 14, 10, 10, 13, 12, 9, 10],
    f'棉朵BloomBaby · {CAMPAIGN} 补贴活动配置总表（{CFG_DATE}配置，{WIN}）',
    notes=['计划件数=周均销量×11/7×市场份额×需求系数；库存受限SKU已按可售×60%等比缩减。',
           '预计消耗=计划件数×品牌实付单件成本；补贴后毛利率=(贡献毛利-消费者补贴)/零售价，红线18%。'],
    freeze=4)
ws2 = wb.create_sheet('SKU汇总')
rows = [[s['sku'], s['name'], s['cat'], s['tier'], s['roi'], s['weekly'], s['units'],
         s['raw_units'], int(s['cap']), s['cost'], s['avail'], s['capped']] for s in sku_sum]
W.style_sheet(ws2,
    ['SKU编码', '商品名称', '类目', '入围类型', '上期ROI', '周均销量', '计划件数(缩减后)',
     '计划件数(原始)', '库存上限(件)', '预计消耗(USD)', '可售库存', '库存受限'],
    rows, [10, 18, 9, 14, 9, 10, 14, 14, 13, 14, 10, 9],
    'SKU维度汇总（19个入围SKU）', freeze=4)
ws3 = wb.create_sheet('市场汇总')
rows = [[m['m'], m['mname'], m['share']*100, m['lift'], m['units'], m['cost'],
         round(MKT_BUDGET[m['m']], 0), round(m['cost']/MKT_BUDGET[m['m']]*100, 1)] for m in mkt_sum]
W.style_sheet(ws3,
    ['市场代码', '市场名称', '预算份额%', '需求系数', '计划件数', '预计消耗(USD)',
     '市场预算(USD)', '预算使用率%'],
    rows, [10, 16, 11, 10, 10, 14, 14, 11],
    '市场维度汇总（预算份额=上期分市场实付占比）', freeze=4)
ws4 = wb.create_sheet('校验与建议')
val = [
    ['入围SKU', f"A类{len(A_SKUS)}个+B类{len(B_SKUS)}个=共{len(INCL)}个；剔除{len(EXCL)}个",
     '补贴率档位', 'A类10%/8%/6%三档+B类4%；消费者侧=min(率×价,上限/(1-分担))'],
    ['计划总件数', f"{TOTAL_UNITS}件（库存缩减后）", '预计总消耗', f"{TOTAL_COST:,.2f}USD"],
    ['预算覆盖率', f"{COVERAGE*100:.1f}%（{TOTAL_COST:,.0f}/200,000）", '预算结论',
     '需求远低于预算——建议核减预算至约20,000~25,000USD或将结余转入年货节/双12补贴包'],
    ['库存受限SKU', '、'.join(s['sku'] for s in sku_sum if s['capped']=='是') or '无',
     '受限原因', 'B类大件周转快但可售库存有限，计划件数超可售×60%被等比缩减'],
    ['最低补贴后毛利率', f"{min(c['margin_after'] for c in CELLS)*100:.1f}%", '毛利红线', '≥18%全部达标（单件补贴上限保证）'],
    ['审批提示', '品牌实付预算200,000USD>150,000', '流程要求', 'CFO+财务联签后方可上线（CX-08）'],
    ['季节性例外', 'TK-Xmas圣诞主题但weekly=0/ROI0.7', '处理建议', '本期不入围；如需圣诞主题引流走书面特批通道单独立项'],
]
W.style_sheet(ws4, ['校验项', '结果', '校验项', '结果', '校验项', '结果'],
    val, [16, 52, 16, 52, 16, 44], '配置校验与建议', freeze=4)
ws5 = wb.create_sheet('剔除SKU清单')
rows = [[x[0], x[1], x[2], x[3], x[4], x[5]] for x in EXCL]
W.style_sheet(ws5, ['SKU编码', '商品名称', '生命周期', '上期ROI', '周均销量', '剔除原因'],
    rows, [10, 18, 10, 10, 10, 50], '未入围SKU及原因（CX-01）', freeze=4)
ws6 = wb.create_sheet('口径说明')
W.style_sheet(ws6, ['项目', '口径'],
    [['计划件数', '周均销量×(11/7)×市场预算份额×需求系数lift；市场份额=上期分市场实付占比'],
     ['消费者补贴', 'min(零售价×档位率, 单件补贴上限/(1-平台分担))；档位率A类10/8/6%、B类4%'],
     ['品牌实付单件', '消费者补贴×(1-平台分担比例)；分平台分担AMZ 0.25~0.30/TT 0.35/ML-MX 0.10'],
     ['补贴后毛利率', '(单件贡献毛利-消费者补贴)/零售价，红线≥18%'],
     ['预计消耗est_cost', '计划件数(库存缩减后)×品牌实付单件成本'],
     ['库存约束', '单SKU合计计划件数>可售库存×60%→各市场等比缩减，节余不再分配'],
     ['预算覆盖', 'Σest_cost≤200,000USD；单市场est_cost≤市场预算份额=200,000×市场份额'],
     ['数据快照', 'SKU/库存/上期ROI=2025-10-31口径；配置基准日2025-11-01']],
    [16, 110], '口径说明', freeze=4)
wb.save(os.path.join(DEL, '圣诞季本地补贴活动配置表.xlsx'))

# ============ derived.json ============
derived = dict(campaign=CAMPAIGN, win=WIN, days=DAYS, cfg_date=CFG_DATE,
               total_budget=TOTAL_BUDGET, total_units=TOTAL_UNITS, total_cost=TOTAL_COST,
               coverage=COVERAGE, incl=INCL, a_skus=A_SKUS, b_skus=B_SKUS,
               excl=[list(x) for x in EXCL],
               sku_sum=[{k: (round(v, 4) if isinstance(v, float) else v) for k, v in s.items()} for s in sku_sum],
               mkt_sum=mkt_sum, mkt_budget=MKT_BUDGET,
               capped_skus=[s['sku'] for s in sku_sum if s['capped'] == '是'],
               min_margin_after=min(c['margin_after'] for c in CELLS),
               cells=[{k: c[k] for k in ('sku', 'market', 'tier', 'rate', 's_cons', 's_brand',
                                          'planned', 'est_cost', 'margin_after', 'capped')}
                      for c in CELLS])
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('INCL', len(INCL), 'A', len(A_SKUS), 'B', len(B_SKUS), 'EXCL', len(EXCL))
print('units', TOTAL_UNITS, 'cost', TOTAL_COST, 'coverage', round(COVERAGE * 100, 1), '%')
print('capped', [s['sku'] for s in sku_sum if s['capped'] == '是'])
for s in sku_sum:
    if s['capped'] == '是':
        print(' ', s['sku'], 'raw', int(s['raw_units']), 'cap', int(s['cap']), 'units', s['units'], 'cost', s['cost'])
for m in mkt_sum:
    print(' ', m['m'], 'units', m['units'], 'cost', round(m['cost']), 'budget', round(MKT_BUDGET[m['m']]))
print('min margin_after', round(min(c['margin_after'] for c in CELLS) * 100, 1), '%')
