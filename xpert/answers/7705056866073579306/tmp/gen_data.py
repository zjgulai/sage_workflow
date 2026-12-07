#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056866073579306 · 本地补贴与活动工作流/筛选本地补贴对象
场景：棉朵BloomBaby 圣诞年末补贴包SUB-2025-XMAS(2025-12-05~12-24,20天)筹备，
筛选SKU×市场补贴对象单元（27 SKU×6市场=162单元）。筛选基准日2025-11-24。
产出：attachments 4份 + tmp/derived.json（筛选判定结果，引擎口径）
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave42_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056866073579306'
ATT = os.path.join(BASE, 'attachments'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(TMP, exist_ok=True)

CAMPAIGN = 'SUB-2025-XMAS'
SCREEN_DATE = '2025-11-24'
WINDOW = '2025-12-05 ~ 2025-12-24（20天）'

# ============ 筛选规则常量（SEL-01~SEL-05，引擎口径） ============
MARGIN_GATE = 0.35      # SEL-01a 贡献毛利率≥35%
ROI_GATE = 1.0          # SEL-01b 上期补贴ROI≥1.0
COVER_WEEKS = 2.0       # SEL-01c/SEL-02 可售覆盖≥周均销量×2
MX_PRICE_MAX = 50.0     # SEL-03 ML-MX建议零售价≤$50
MX_WEIGHT_MAX = 3.0     # SEL-04 ML-MX单件毛重<3.0kg
MKT_CAP = 15            # SEL-05 单市场入选SKU≤15（按贡献毛利率降序，备选池递补）

# 市场需求权重（占全球周均销量比例，合计100%）与仓配映射
MARKET_SHARE = {'AMZ-US': 0.28, 'AMZ-DE': 0.14, 'AMZ-UK': 0.11,
                'TT-US': 0.22, 'TT-UK': 0.10, 'ML-MX': 0.15}
MARKET_WAREHOUSE = {'AMZ-US': 'fba_us', 'AMZ-DE': 'fba_eu', 'AMZ-UK': 'fba_eu',
                    'TT-US': 'fba_us', 'TT-UK': 'fba_eu', 'ML-MX': 'mx'}
WH_NAME = {'hz': '杭州仓', 'fba_us': 'FBA美西', 'fba_eu': 'FBA欧洲', 'mx': '墨西哥海外仓'}


def seasonal_tail(sku):
    e = W.SKU_ECON[sku]
    return e['lifecycle'] == '季节性' and e['aging'] == '高'


def sku_gate(sku):
    """SEL-01 SKU级硬门槛。返回 (通过?, 失败原因列表)。"""
    e = W.SKU_ECON[sku]
    fails = []
    m = W.contrib_margin(sku)
    roi = W.SUMMER_ROI.get(sku)
    cov = W.avail_total(sku) / e['weekly'] if e['weekly'] else 0.0
    if m < MARGIN_GATE:
        fails.append(f'SEL-01a贡献毛利率{m*100:.1f}%<{MARGIN_GATE*100:.0f}%')
    if roi is not None and roi < ROI_GATE:
        fails.append(f'SEL-01b上期ROI={roi}<{ROI_GATE}')
    if cov < COVER_WEEKS:
        fails.append(f'SEL-01c可售覆盖{cov:.2f}周<{COVER_WEEKS}周')
    if seasonal_tail(sku):
        fails.append('SEL-01d季节性SKU+高库龄风险')
    return (len(fails) == 0), fails


def cell_screen(sku, mkt):
    """单元格筛选。返回 dict：各gate结果与最终判定。"""
    e = W.SKU_ECON[sku]
    wh = MARKET_WAREHOUSE[mkt]
    mstock = e[wh]
    mweekly = e['weekly'] * MARKET_SHARE[mkt]
    mcov = mstock / mweekly if mweekly else 0.0
    g1_ok, g1_fails = sku_gate(sku)
    g2_ok = mcov >= COVER_WEEKS
    g2_detail = f'市场周均{mweekly:.1f}件/仓库存{mstock}件/覆盖{mcov:.2f}周'
    g3_ok = True; g3_detail = '—'
    g4_ok = True; g4_detail = '—'
    if mkt == 'ML-MX':
        g3_ok = e['price'] <= MX_PRICE_MAX
        g3_detail = f"零售价${e['price']}{'≤' if g3_ok else '>'}${MX_PRICE_MAX}"
        g4_ok = e['weight'] < MX_WEIGHT_MAX
        g4_detail = f"毛重{e['weight']}kg{'<' if g4_ok else '≥'}{MX_WEIGHT_MAX}kg"
    passed_all = g1_ok and g2_ok and g3_ok and g4_ok
    return dict(sku=sku, market=mkt, g1_ok=g1_ok, g1_fails=g1_fails,
                g2_ok=g2_ok, g2_detail=g2_detail, mcov=round(mcov, 3),
                g3_ok=g3_ok, g3_detail=g3_detail,
                g4_ok=g4_ok, g4_detail=g4_detail,
                margin=W.contrib_margin(sku), cap=W.unit_subsidy_cap(sku),
                roi=W.SUMMER_ROI.get(sku), passed=passed_all)


def main():
    # 全量162单元格筛选
    cells = []
    for sku in W.SKU_ORDER:
        for mkt in W.MARKETS:
            cells.append(cell_screen(sku, mkt))

    # SEL-05 每市场上限：过全部gate的单元按贡献毛利率降序取前15，其余进备选池
    for mkt in W.MARKETS:
        passed = [c for c in cells if c['market'] == mkt and c['passed']]
        passed.sort(key=lambda c: (-c['margin'], -c['cap'], c['sku']))
        for rank, c in enumerate(passed, 1):
            c['rank'] = rank
            c['final'] = '入选' if rank <= MKT_CAP else '备选'
        for c in cells:
            if c['market'] == mkt and not c['passed']:
                c['rank'] = None
                c['final'] = '排除'

    # 汇总
    sku_excluded = [s for s in W.SKU_ORDER if not sku_gate(s)[0]]
    per_market = {}
    for mkt in W.MARKETS:
        mc = [c for c in cells if c['market'] == mkt]
        per_market[mkt] = dict(
            candidates=len(mc),
            g1_pass=sum(1 for c in mc if c['g1_ok']),
            g2_pass=sum(1 for c in mc if c['g1_ok'] and c['g2_ok']),
            final_pass=sum(1 for c in mc if c['final'] == '入选'),
            backup=sum(1 for c in mc if c['final'] == '备选'),
            excluded=sum(1 for c in mc if c['final'] == '排除'))
    per_sku = {}
    for sku in W.SKU_ORDER:
        sc = [c for c in cells if c['sku'] == sku]
        per_sku[sku] = dict(
            g1_ok=sku_gate(sku)[0], g1_fails=sku_gate(sku)[1],
            selected=[c['market'] for c in sc if c['final'] == '入选'],
            backup=[c['market'] for c in sc if c['final'] == '备选'],
            n_sel=sum(1 for c in sc if c['final'] == '入选'))

    # ============ 附件01 SKU主数据与库存 ============
    wb = Workbook(); ws = wb.active; ws.title = 'SKU主数据'
    rows = []
    for sku in W.SKU_ORDER:
        e = W.SKU_ECON[sku]
        rows.append([sku, e['name'], e['cat1'], e['cat2'], e['lifecycle'], e['aging'],
                     e['cost'], e['price'], e['weight'], e['headway'], e['margin_target'],
                     e['weekly'], e['hz'], e['fba_us'], e['fba_eu'], e['mx'],
                     W.avail_total(sku),
                     round(W.avail_total(sku) / e['weekly'], 2) if e['weekly'] else 0,
                     W.contrib_margin(sku), W.contrib_amount(sku), W.unit_subsidy_cap(sku),
                     W.SUMMER_ROI.get(sku, '—')])
    W.style_sheet(ws,
        ['SKU编码', '商品名称', '一级类目', '二级类目', '生命周期', '库龄风险',
         '采购成本USD', '建议零售价USD', '单件毛重kg', '单件头程USD', '目标毛利率',
         '周均销量(件)', '杭州仓', 'FBA美西', 'FBA欧洲', '墨西哥仓', '可售合计',
         '总覆盖(周)', '贡献毛利率', '单件贡献毛利USD', '单件补贴上限USD', '上期ROI'],
        rows,
        [9, 16, 8, 10, 9, 8, 11, 13, 10, 11, 10, 11, 8, 9, 9, 10, 9, 9, 10, 13, 13, 8],
        '27个SKU经济主数据与分仓库存（库存快照2025-10-31；可售合计=杭州+FBA美西+FBA欧洲+墨西哥仓，在途不计）',
        notes=['贡献毛利率=（零售价×(1-平台佣金15%)-采购成本-头程）/零售价；单件补贴上限=贡献毛利-零售价×18%。',
               '上期ROI=SUB-2025-SUMMER补贴包分SKU补贴ROI（增量贡献毛利/品牌实付补贴）。',
               '总覆盖=可售合计/周均销量；市场覆盖=对应仓库存/(周均销量×市场需求权重)。'],
        freeze=4)
    wb.save(os.path.join(ATT, '附件01_SKU主数据与库存.xlsx'))

    # ============ 附件02 筛选规则与阈值 ============
    wb = Workbook(); ws = wb.active; ws.title = '筛选规则'
    W.style_sheet(ws, ['规则编号', '层级', '规则内容', '阈值/口径', '未通过处理'], [
        ['SEL-01a', 'SKU级硬门槛', '贡献毛利率≥35%', '贡献毛利率=(零售价×85%-成本-头程)/零售价', '该SKU全部6市场单元排除'],
        ['SEL-01b', 'SKU级硬门槛', '上期补贴ROI≥1.0', 'SUMMER_ROI（SUB-2025-SUMMER复盘）', '该SKU全部6市场单元排除'],
        ['SEL-01c', 'SKU级硬门槛', '可售库存覆盖≥2周', '可售合计/周均销量≥2.0', '该SKU全部6市场单元排除'],
        ['SEL-01d', 'SKU级硬门槛', '季节性SKU不得为高库龄风险', 'lifecycle=季节性且aging=高→排除', '该SKU全部6市场单元排除'],
        ['SEL-02', '市场级', '市场仓覆盖≥2周', '对应仓库存/(周均销量×市场权重)≥2.0', '该SKU×市场单元排除'],
        ['SEL-03', '市场级(ML-MX)', '建议零售价≤$50', '仅适用ML-MX，墨西哥价格敏感', '该单元排除'],
        ['SEL-04', '市场级(ML-MX)', '单件毛重<3.0kg', '仅适用ML-MX，跨境大件履约成本', '该单元排除'],
        ['SEL-05', '市场级', '单市场入选SKU≤15个', '过全部gate后按贡献毛利率降序取前15，余者进备选池', '排名>15转备选池'],
    ], [10, 14, 34, 52, 30],
        f'棉朵BloomBaby · 本地补贴对象筛选规则（SEL-01~SEL-05，{CAMPAIGN}适用）',
        notes=['执行顺序：先SEL-01判SKU级（任一子项失败→该SKU全市场排除），再SEL-02~04逐单元判定，最后SEL-05市场内排名截断。',
               'SEL-01为"且"关系四个子条件全过才算SKU级通过；SEL-02~04为逐单元独立判定。',
               '备选池=过全部gate但排名>15的单元，主选SKU下线时按排名递补。'],
        freeze=4)
    wb.save(os.path.join(ATT, '附件02_筛选规则与阈值.xlsx'))

    # ============ 附件03 市场需求与仓配 ============
    wb = Workbook(); ws = wb.active; ws.title = '市场需求与仓配'
    W.style_sheet(ws, ['渠道市场', '市场需求权重', '对应库存仓', '仓类型', '市场周均销量算法', 'ML-MX专项限制'], [
        ['Amazon US', '28%', 'FBA美西(fba_us)', '平台仓', 'SKU周均销量×28%', '—'],
        ['Amazon DE', '14%', 'FBA欧洲(fba_eu)', '平台仓', 'SKU周均销量×14%', '—'],
        ['Amazon UK', '11%', 'FBA欧洲(fba_eu)', '平台仓', 'SKU周均销量×11%', '—'],
        ['TikTok Shop US', '22%', 'FBA美西(fba_us)', '平台仓', 'SKU周均销量×22%', '—'],
        ['TikTok Shop UK', '10%', 'FBA欧洲(fba_eu)', '平台仓', 'SKU周均销量×10%', '—'],
        ['MercadoLibre MX', '15%', '墨西哥海外仓(mx)', '海外仓', 'SKU周均销量×15%', '零售价≤$50且毛重<3.0kg'],
    ], [16, 13, 18, 9, 24, 26],
        '六市场需求权重与仓配映射（合计100%）',
        notes=['市场需求权重=该市场占品牌全球周均销量比例，源自2025年Q3渠道销售结构。',
               '市场覆盖=对应仓可售库存/市场周均销量；TT-US与AMZ-US共用FBA美西仓、DE/UK共用FBA欧洲仓。',
               'ML-MX走墨西哥海外仓独立库存，且受SEL-03价格带与SEL-04大件限制。'],
        freeze=4)
    ws2 = wb.create_sheet('活动信息')
    W.style_sheet(ws2, ['项目', '内容'], [
        ['活动包', f'{CAMPAIGN} 圣诞年末本地补贴包'],
        ['活动窗口', WINDOW],
        ['筛选基准日', SCREEN_DATE],
        ['筛选范围', '27个在售SKU×6渠道市场=162个补贴对象单元'],
        ['预算口径', '品牌实付USD（各市场预算在规则确认后另行分配）'],
        ['补贴形式', '平台券+卖家直降并行；单件补贴≤单件补贴上限'],
    ], [16, 90], '活动基本信息', freeze=4)
    wb.save(os.path.join(ATT, '附件03_市场需求与仓配.xlsx'))

    # ============ 附件04 上期补贴绩效 ============
    wb = Workbook(); ws = wb.active; ws.title = '上期补贴绩效'
    rows = []
    for sku in W.SKU_ORDER:
        e = W.SKU_ECON[sku]
        rows.append([sku, e['name'], W.SUMMER_ROI.get(sku, '—'), W.SUMMER_SPEND.get(sku, '—'),
                     '通过' if sku_gate(sku)[0] else '排除:' + ';'.join(sku_gate(sku)[1])])
    W.style_sheet(ws, ['SKU编码', '商品名称', '上期补贴ROI', '上期实付补贴USD', 'SEL-01判定'],
        rows, [10, 18, 12, 16, 60],
        '上期补贴包SUB-2025-SUMMER分SKU绩效（2025-09-30复盘导出）',
        notes=['ROI=增量贡献毛利/品牌实付补贴；ROI<1.0判定为无效补贴SKU。',
               'SEL-01判定列为本次筛选引擎的SKU级门槛结果，供交叉核对。'],
        freeze=4)
    wb.save(os.path.join(ATT, '附件04_上期补贴绩效.xlsx'))

    # ============ derived.json ============
    derived = dict(
        campaign=CAMPAIGN, screen_date=SCREEN_DATE, window=WINDOW,
        rules=dict(margin_gate=MARGIN_GATE, roi_gate=ROI_GATE, cover_weeks=COVER_WEEKS,
                   mx_price_max=MX_PRICE_MAX, mx_weight_max=MX_WEIGHT_MAX, mkt_cap=MKT_CAP),
        market_share=MARKET_SHARE, market_warehouse=MARKET_WAREHOUSE,
        cells=[{k: v for k, v in c.items()} for c in cells],
        per_market=per_market, per_sku={k: {kk: vv for kk, vv in v.items() if kk != 'g1_fails'} | {'g1_fails': v['g1_fails']} for k, v in per_sku.items()},
        sku_excluded=sku_excluded,
        totals=dict(
            cells=len(cells),
            sku_pass=len(W.SKU_ORDER) - len(sku_excluded),
            selected=sum(1 for c in cells if c['final'] == '入选'),
            backup=sum(1 for c in cells if c['final'] == '备选'),
            excluded=sum(1 for c in cells if c['final'] == '排除')),
    )
    json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'),
              ensure_ascii=False, indent=1, default=str)

    print('SKU excluded:', sku_excluded)
    print('totals:', derived['totals'])
    for mkt in W.MARKETS:
        print(mkt, per_market[mkt])


if __name__ == '__main__':
    main()
