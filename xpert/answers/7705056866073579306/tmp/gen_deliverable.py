#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056866073579306 · 交付物《圣诞年末补贴对象筛选结果（SUB-2025-XMAS）.xlsx》生成。"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave42_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056866073579306'
TMP = os.path.join(BASE, 'tmp'); DEL = os.path.join(BASE, 'deliverables')
os.makedirs(DEL, exist_ok=True)
der = json.load(open(os.path.join(TMP, 'derived.json')))
cells = der['cells']

wb = Workbook()

# ============ Sheet1 筛选结果矩阵 ============
ws = wb.active; ws.title = '筛选结果矩阵'
rows = []
for c in cells:
    fails = []
    if not c['g1_ok']:
        fails.extend(c['g1_fails'])
    if c['g1_ok'] and not c['g2_ok']:
        fails.append(f"SEL-02市场覆盖{c['mcov']:.2f}周<2.0")
    if not c['g3_ok']:
        fails.append('SEL-03零售价>$50')
    if not c['g4_ok']:
        fails.append('SEL-04毛重≥3.0kg')
    e = W.SKU_ECON[c['sku']]
    rows.append([c['sku'], W.SKU_NAME[c['sku']], W.MARKET_NAME[c['market']],
                 '过' if c['g1_ok'] else '拒',
                 '过' if c['g2_ok'] else '拒', c['g2_detail'],
                 '过' if c['g3_ok'] else '拒',
                 '过' if c['g4_ok'] else '拒',
                 c['final'], c['rank'] if c['rank'] else '—',
                 '；'.join(fails) if fails else ('SEL-05排名第'+str(c['rank'])+'名' if c['final']=='备选' else '全部gate通过')])
W.style_sheet(ws,
    ['SKU编码', '商品名称', '渠道市场', 'SEL-01 SKU级', 'SEL-02市场覆盖', '覆盖明细',
     'SEL-03价格带', 'SEL-04大件', '最终判定', '市场内排名', '判定依据'],
    rows,
    [9, 15, 15, 11, 12, 40, 11, 10, 9, 9, 70],
    '162个SKU×市场补贴对象单元筛选结果矩阵（SUB-2025-XMAS，基准日2025-11-24）',
    notes=['判定顺序：SEL-01→SEL-02/03/04→SEL-05；SEL-01失败则后续gate不再判定（显示"过"为占位）。',
           '入选=过全部gate且市场内贡献毛利率排名≤15；备选=过全部gate但排名>15；排除=任一gate未过。',
           '市场内排名按贡献毛利率降序、单件补贴上限降序、SKU编码升序。'],
    freeze=4, warn_col=8,
    warn_rows={i for i, r in enumerate(rows, 1) if r[8] == '排除'})

# ============ Sheet2 分市场汇总 ============
ws2 = wb.create_sheet('分市场汇总')
rows = []
for m in W.MARKETS:
    p = der['per_market'][m]
    rows.append([W.MARKET_NAME[m], p['candidates'], p['g1_pass'], p['g2_pass'],
                 p['final_pass'], p['backup'], p['excluded'],
                 f"{p['final_pass']/p['candidates']*100:.1f}%"])
W.style_sheet(ws2, ['渠道市场', '候选单元', 'SEL-01通过', 'SEL-02通过', '入选', '备选', '排除', '入选率(分母=候选27)'],
    rows, [16, 10, 11, 11, 8, 8, 8, 18],
    '分市场筛选漏斗汇总',
    notes=['入选率分母=该市场候选单元27个（27 SKU×1市场）；ML-MX另经SEL-03/04过滤故入选率最低40.7%。',
           '五个非MX市场SEL-02后均剩19~20个单元，SEL-05截断至15个+备选池。'],
    freeze=4)

# ============ Sheet3 分SKU汇总 ============
ws3 = wb.create_sheet('分SKU汇总')
rows = []
for sku in W.SKU_ORDER:
    p = der['per_sku'][sku]
    e = W.SKU_ECON[sku]
    status = '全市场排除' if p['n_sel'] == 0 and p['backup'] == [] and not p['g1_ok'] else \
             ('仅备选池' if p['n_sel'] == 0 else f"入选{p['n_sel']}市场")
    rows.append([sku, e['name'], '过' if p['g1_ok'] else '拒',
                 ';'.join(p['g1_fails']) if p['g1_fails'] else '—',
                 p['n_sel'], '、'.join(p['selected']) if p['selected'] else '—',
                 '、'.join(p['backup']) if p['backup'] else '—', status])
W.style_sheet(ws3, ['SKU编码', '商品名称', 'SEL-01', 'SKU级失败原因', '入选市场数', '入选市场', '备选市场', '结论'],
    rows, [9, 15, 8, 60, 10, 60, 40, 12],
    '分SKU筛选结果汇总（27个SKU）',
    notes=['6个SKU因SEL-01全市场排除：BB-1000/BB-1100(毛利率<35%等)、SW-01/BB-Rain/CM-Winter/TK-Xmas(季节性+高库龄+ROI<1)。',
           'NB-DB01上期ROI最高(1.9)但贡献毛利率46.7%在五大市场均排第16名进备选池——SEL-05按毛利率排序的口径局限。',
           'CS-200/MB-300/FM-02/CM-90过全部gate但五大市场排名均>15，仅入备选池。'],
    freeze=4)

# ============ Sheet4 备选池与递补规则 ============
ws4 = wb.create_sheet('备选池')
rows = []
for c in cells:
    if c['final'] == '备选':
        rows.append([W.MARKET_NAME[c['market']], c['sku'], W.SKU_NAME[c['sku']],
                     c['rank'], c['margin'], c['cap'], c['roi'], c['g2_detail']])
W.style_sheet(ws4, ['渠道市场', 'SKU编码', '商品名称', '市场内排名', '贡献毛利率', '单件补贴上限USD', '上期ROI', '市场覆盖明细'],
    rows, [16, 9, 15, 9, 11, 15, 9, 40],
    '备选池清单（24个单元=过全部gate但排名>15）',
    notes=['递补规则：主选SKU因缺货/违规下线时，按市场内排名从第16名起依次递补。',
           '备选池SKU均通过SEL-01~04全部gate，仅因SEL-05排名未入选。',
           '重点提示：NB-DB01(上期ROI=1.9)在五大市场均列第16名备选，建议复核SEL-05排序口径是否应纳入ROI权重。'],
    freeze=4)

# ============ Sheet5 口径说明 ============
ws5 = wb.create_sheet('口径说明')
W.style_sheet(ws5, ['项目', '说明'], [
    ['筛选对象', '27个在售SKU×6渠道市场=162个补贴对象单元；季节性SKU按库龄风险处理。'],
    ['SKU级门槛SEL-01', '贡献毛利率≥35%且上期ROI≥1.0且可售覆盖≥2周且非季节性+高库龄，四项全过才进入市场级判定。'],
    ['市场覆盖SEL-02', '市场周均销量=SKU周均销量×市场需求权重；覆盖=对应仓库存/市场周均销量≥2.0周。'],
    ['ML-MX专项SEL-03/04', '仅ML-MX适用：零售价≤$50且单件毛重<3.0kg（价格敏感+跨境大件履约成本）。'],
    ['市场上限SEL-05', '每市场入选≤15个，按贡献毛利率降序、补贴上限降序、SKU编码升序；排名>15进备选池。'],
    ['数据基准', '库存快照2025-10-31；上期ROI为SUB-2025-SUMMER复盘（2025-09-30导出）；筛选基准日2025-11-24。'],
    ['边界说明', 'MB-300在AMZ-US覆盖1.97周<2.0被排除（差0.03周）；NB-Pull仅FBA美西仓库存支撑美国双市场。'],
], [18, 100], '口径说明', freeze=4)
wb.save(os.path.join(DEL, '圣诞年末补贴对象筛选结果（SUB-2025-XMAS）.xlsx'))
print('saved deliverable')
