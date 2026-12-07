#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056098366197544 · 交付物《双11补贴增量订单评估报告.xlsx》生成。"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave42_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056098366197544'
TMP = os.path.join(BASE, 'tmp'); DEL = os.path.join(BASE, 'deliverables')
os.makedirs(DEL, exist_ok=True)
der = json.load(open(os.path.join(TMP, 'derived.json')))
total = der['total']; mkt = der['mkt_sum']; skus = der['sku_sum']
CAMPAIGN_SKUS = list(skus.keys())

def roi_of(spend, margin):
    return round(margin / spend, 2) if spend else 0

wb = Workbook()

# ============ Sheet1 评估总览 ============
ws = wb.active; ws.title = '评估总览'
W.style_sheet(ws, ['指标', '数值', '口径/说明'], [
    ['活动包', 'SUB-2025-1111 双11本地补贴包', '2025-11-01~11-21，13SKU×6市场=78单元'],
    ['活动期订单数', f"{total['orders']:,}", '附件01合计'],
    ['活动期GMV(USD)', f"${total['gmv']:,.2f}", 'USD折算'],
    ['品牌实付补贴(USD)', f"${total['spend']:,.2f}", '已扣平台分担'],
    ['补贴订单数', f"{total['sub_orders']:,}", '其中使用补贴券的订单'],
    ['基线预期订单', '—', '基线日均×有效天数（分市场/分SKU见明细表）'],
    ['增量订单(毛口径)', f"+{total['incr_orders']:,.1f}", 'INC-02：实际-基线预期，未扣退货'],
    ['增量GMV(USD)', f"+${total['incr_gmv']:,.2f}", 'INC-03'],
    ['增量贡献毛利(USD)', f"+${total['incr_margin']:,.2f}", 'INC-04：增量订单×单件贡献毛利'],
    ['整体补贴ROI', f"{total['roi']:.2f}", 'INC-05：增量贡献毛利/品牌实付补贴，≥1.0为有效'],
    ['新客订单增量', f"+{total['new_incr']:,.1f}", 'INC-06参考指标；占增量订单58%'],
    ['退货订单', f"{total['refunds']:,}", '活动期退货，未计入增量扣减'],
    ['无效补贴单元', f"{len(der['neg_cells'])}个", 'INC-07：增量订单≤0，全部位于TT-UK'],
], [22, 18, 90],
    '棉朵BloomBaby · SUB-2025-1111补贴增量评估总览（评估基准日2025-11-24）',
    notes=['增量为毛口径：不扣退货，退货订单单列；有效补贴天数按附件04执行记录（TT-UK=18天、ML-MX=14天）。',
           'ROI=增量贡献毛利/品牌实付补贴；分母已扣除平台分担部分。'], freeze=4)

# ============ Sheet2 分市场增量明细 ============
ws2 = wb.create_sheet('分市场增量明细')
rows = []
for m in W.MARKETS:
    v = mkt[m]
    roi = roi_of(v['spend'], v['incr_margin'])
    budget = der['market_budget'][m]
    status = '无效(ROI<1)' if roi < 1 else ('边际(ROI≈1)' if roi < 1.1 else '有效')
    if m == 'TT-UK':
        status = '无效+超支'
    rows.append([W.MARKET_NAME[m], der['eff_days'][m], v['orders'], v['gmv'],
                 v['sub_orders'], budget, v['spend'], round(v['spend']/budget*100, 1),
                 v['incr_orders'], v['incr_gmv'], v['incr_margin'], roi,
                 v['new_incr'], status])
W.style_sheet(ws2,
    ['渠道市场', '有效天数', '活动期订单', '活动期GMV(USD)', '补贴订单', '预算(USD)',
     '实付补贴(USD)', '预算消耗率', '增量订单', '增量GMV(USD)', '增量贡献毛利(USD)',
     '补贴ROI', '新客订单增量', '评估结论'],
    rows, [16, 9, 11, 13, 10, 11, 13, 10, 10, 13, 16, 9, 12, 16],
    '分市场补贴增量明细（按增量订单降序）',
    notes=['增量订单=活动期订单-基线日均×有效天数（INC-02）；TT-UK增量GMV为负但增量订单微正——增量集中在低客单SKU。',
           'TT-UK实付$1,099超预算$1,000（109.9%）且ROI=-0.03，为无效+超支双重异常。',
           'AMZ-UK ROI0.83<1为第二无效市场；ML-MX ROI1.39但预算消耗率仅74.4%存在预算闲置。'],
    freeze=4, warn_col=14,
    warn_rows={i for i, r in enumerate(rows, 1) if '无效' in str(r[13])})

# ============ Sheet3 分SKU增量明细 ============
ws3 = wb.create_sheet('分SKU增量明细')
sku_rows = []
for s in CAMPAIGN_SKUS:
    v = skus[s]; e = W.SKU_ECON[s]
    sku_rows.append([s, e['name'], e['cat1'], v['orders'], v['gmv'], v['spend'],
                     v['incr_orders'], v['incr_gmv'], v['incr_margin'], v['roi'],
                     v['neg'], v['new_incr']])
sku_rows.sort(key=lambda r: -r[6])
W.style_sheet(ws3,
    ['SKU编码', '商品名称', '一级类目', '活动期订单', '活动期GMV(USD)', '实付补贴(USD)',
     '增量订单', '增量GMV(USD)', '增量贡献毛利(USD)', '补贴ROI', '负增量单元数', '新客订单增量'],
    sku_rows, [10, 18, 9, 11, 13, 13, 10, 13, 16, 9, 12, 12],
    '分SKU补贴增量明细（按增量订单降序）',
    notes=['负增量单元数=该SKU在6市场中增量订单≤0的市场数；全部集中于TT-UK。',
           'SW-60感统球ROI0.81为最低有效边缘，增量主要靠低价走量；BS-300洗发沐浴增量订单最多。',
           'ROI=增量贡献毛利/实付补贴；增量贡献毛利=增量订单×单件贡献毛利(附件05)。'],
    freeze=4, warn_col=10,
    warn_rows={i for i, r in enumerate(sku_rows, 1) if r[9] < 1.0})

# ============ Sheet4 无效补贴清单 ============
ws4 = wb.create_sheet('无效补贴清单')
neg = der['neg_cells']
neg_spend = round(sum(c['spend'] for c in neg), 2)
rows = []
cell_map = {(c['sku'], c['market']): c for c in der['cells']}
for c in neg:
    cell = cell_map[(c['sku'], c['market'])]
    rows.append([c['sku'], W.SKU_NAME[c['sku']], W.MARKET_NAME[c['market']],
                 cell['orders'], c['expected'], c['incr_orders'], c['incr_gmv'], c['spend'],
                 'TT-UK平台券发放延迟+达人档期冲突，需求被分流',
                 '暂停该SKU×市场补贴或并入TT-US主推'])
W.style_sheet(ws4,
    ['SKU编码', '商品名称', '渠道市场', '活动期订单', '基线预期订单', '增量订单',
     '增量GMV(USD)', '实付补贴(USD)', '归因', '建议动作'],
    rows, [10, 18, 14, 12, 14, 10, 13, 14, 44, 34],
    '无效补贴单元清单（INC-07：增量订单≤0，共5个，全部位于TT-UK）',
    notes=['增量订单为毛口径小数（基线预期为小数）；≤0即判定无效。',
           f'5个无效单元合计实付补贴${neg_spend:,.2f}，建议回收或转投TT-US。'],
    freeze=4, warn_col=6, warn_rows=set(range(1, len(rows) + 1)))

# ============ Sheet5 口径说明 ============
ws5 = wb.create_sheet('口径说明')
W.style_sheet(ws5, ['项目', '说明'], [
    ['增量口径', 'INC-02增量订单=活动期订单-基线日均×有效补贴天数；毛口径未扣退货。'],
    ['基线口径', '2025-10-01~10-28共28天无补贴；日均=28天总量/28保留2位小数。'],
    ['有效天数', 'TT-UK自11-04(18天)、ML-MX自11-08(14天)起算，其余市场21天。'],
    ['GMV口径', '各市场售价按USD锚定价折算；EUR/USD0.91、GBP/USD1.27、MXN/USD17.32(2025-10均值)。'],
    ['补贴口径', '品牌实付补贴=补贴券订单×SKU平均每单补贴(上限55%封顶$5)；平台分担不计入。'],
    ['ROI口径', 'ROI=Σ增量贡献毛利/Σ品牌实付补贴；增量贡献毛利=增量订单×单件贡献毛利。'],
    ['数据噪声', '订单数为平台后台口径含未付款订单；退货单列不扣减增量。'],
], [14, 100], '口径说明', freeze=4)
wb.save(os.path.join(DEL, '双11补贴增量订单评估报告.xlsx'))
print('saved deliverable')
