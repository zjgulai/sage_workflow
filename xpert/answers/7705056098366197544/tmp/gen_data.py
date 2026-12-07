#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056098366197544 · 本地补贴与活动工作流/评估补贴增量订单
场景：棉朵BloomBaby 双11补贴包SUB-2025-1111(2025-11-01~11-21)已结束，
复盘补贴增量订单。13个A级主推SKU×6市场=78个评估单元。
产出：attachments 5份 + tmp/derived.json（增量评估结果，引擎口径）
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave42_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056098366197544'
ATT = os.path.join(BASE, 'attachments'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============================================================
# 活动与口径常量
# ============================================================
CAMPAIGN = 'SUB-2025-1111'
CAMP_START, CAMP_END = '2025-11-01', '2025-11-21'
BASE_START, BASE_END = '2025-10-01', '2025-10-28'   # 基线28天
BASE_DAYS = 28
# 有效补贴天数（附件04执行记录）：TT-UK 11-04上线18天，ML-MX 11-08上线14天
EFF_DAYS = {'AMZ-US': 21, 'AMZ-DE': 21, 'AMZ-UK': 21, 'TT-US': 21, 'TT-UK': 18, 'ML-MX': 14}
ONLINE_DATE = {'AMZ-US': '2025-11-01', 'AMZ-DE': '2025-11-01', 'AMZ-UK': '2025-11-01',
               'TT-US': '2025-11-01', 'TT-UK': '2025-11-04', 'ML-MX': '2025-11-08'}
OFFLINE_DATE = {m: CAMP_END for m in W.MARKETS}
# 市场销量份额（占品牌六市场覆盖销量比；其余8%为独立站/天猫等非补贴渠道）
MKT_SHARE = {'AMZ-US': 0.30, 'AMZ-DE': 0.15, 'AMZ-UK': 0.12,
             'TT-US': 0.18, 'TT-UK': 0.08, 'ML-MX': 0.09}
# 市场uplift系数与新客占比（TT-UK平台券发放延迟+达人档期冲突，uplift<1为设计的无效补贴市场）
MKT_UPLIFT = {'AMZ-US': 1.35, 'AMZ-DE': 1.22, 'AMZ-UK': 1.15,
              'TT-US': 1.45, 'TT-UK': 0.96, 'ML-MX': 1.30}
MKT_NEW_CAMP = {'AMZ-US': 0.30, 'AMZ-DE': 0.27, 'AMZ-UK': 0.26,
                'TT-US': 0.33, 'TT-UK': 0.28, 'ML-MX': 0.31}
MKT_NEW_BASE = {'AMZ-US': 0.20, 'AMZ-DE': 0.18, 'AMZ-UK': 0.17,
                'TT-US': 0.22, 'TT-UK': 0.19, 'ML-MX': 0.21}
MKT_REFUND = {'AMZ-US': 0.025, 'AMZ-DE': 0.030, 'AMZ-UK': 0.032,
              'TT-US': 0.045, 'TT-UK': 0.048, 'ML-MX': 0.055}
# 13个A级SKU（与任务A分层结果一致）
CAMPAIGN_SKUS = ['NB-DB01', 'NB-DB02', 'NB-Pull', 'FW-80', 'BF-150', 'BF-250',
                 'SC-250', 'PT-03', 'MP-60', 'BS-300', 'CM-50', 'TK-100', 'SW-60']
# SKU级uplift修正系数（0.90~1.15）
SKU_UPLIFT = {'NB-DB01': 1.10, 'NB-DB02': 1.08, 'NB-Pull': 1.05, 'FW-80': 1.12,
              'BF-150': 1.06, 'BF-250': 1.04, 'SC-250': 1.09, 'PT-03': 0.98,
              'MP-60': 1.07, 'BS-300': 1.11, 'CM-50': 1.13, 'TK-100': 1.02, 'SW-60': 0.95}
# 件均件数/单（耗材高复购，其余耐用品低复购）
QTY_PER_ORDER = {s: (1.45 if W.SKU_ECON[s]['cat1'] == '消耗品' else 1.18) for s in CAMPAIGN_SKUS}
# 平均每补贴订单品牌实付补贴(USD)=min(单件补贴上限×55%, $5)
AVG_SUBSIDY = {s: round(min(W.unit_subsidy_cap(s) * 0.55, 5.0), 2) for s in CAMPAIGN_SKUS}
# 补贴券使用率（补贴订单/总订单）
SUB_USE_RATE = {'AMZ-US': 0.62, 'AMZ-DE': 0.58, 'AMZ-UK': 0.55,
                'TT-US': 0.68, 'TT-UK': 0.60, 'ML-MX': 0.52}


def jitter(sku, mkt):
    """确定性±3%抖动（可复算；crc32保证跨进程稳定）。"""
    import zlib
    h = zlib.crc32((sku + '|' + mkt).encode()) % 1000
    return 0.97 + 0.06 * (h / 1000.0)


def build_cells():
    """生成78个SKU×市场评估单元。"""
    cells = []
    for sku in CAMPAIGN_SKUS:
        e = W.SKU_ECON[sku]
        weekly = e['weekly']
        qpo = QTY_PER_ORDER[sku]
        price = e['price']
        contrib = W.contrib_amount(sku)
        for m in W.MARKETS:
            share = MKT_SHARE[m]
            # ---- 基线日均 ----
            b_daily_orders = round(weekly * share / 7, 2)
            b_daily_qty = round(b_daily_orders * qpo, 2)
            b_daily_gmv = round(b_daily_qty * price, 2)
            b_daily_new = round(b_daily_orders * MKT_NEW_BASE[m], 2)
            # ---- 活动期实际 ----
            days = EFF_DAYS[m]
            expected = b_daily_orders * days
            uplift = MKT_UPLIFT[m] * SKU_UPLIFT[sku] * jitter(sku, m)
            orders = max(0, round(expected * uplift))
            qty = int(round(orders * qpo))
            gmv = round(qty * price, 2)
            sub_orders = int(round(orders * SUB_USE_RATE[m]))
            # 品牌实付补贴 = 补贴订单 × 平均每单补贴（先按SKU均值，市场层再校准）
            spend = round(sub_orders * AVG_SUBSIDY[sku], 2)
            refunds = int(round(orders * MKT_REFUND[m]))
            new_orders = int(round(orders * MKT_NEW_CAMP[m]))
            # ---- 增量（毛口径，未扣退货） ----
            incr_orders = round(orders - expected, 1)
            incr_gmv = round(gmv - b_daily_gmv * days, 2)
            incr_margin = round(incr_orders * contrib, 2)
            cells.append(dict(sku=sku, market=m, eff_days=days,
                              b_daily_orders=b_daily_orders, b_daily_qty=b_daily_qty,
                              b_daily_gmv=b_daily_gmv, b_daily_new=b_daily_new,
                              orders=orders, qty=qty, gmv=gmv, sub_orders=sub_orders,
                              spend=spend, refunds=refunds, new_orders=new_orders,
                              incr_orders=incr_orders, incr_gmv=incr_gmv,
                              incr_margin=incr_margin, contrib=contrib,
                              expected=round(expected, 1)))
    return cells


def main():
    cells = build_cells()
    # 市场汇总（供执行记录与golden）
    mkt_sum = {}
    for m in W.MARKETS:
        mc = [c for c in cells if c['market'] == m]
        mkt_sum[m] = dict(
            orders=sum(c['orders'] for c in mc),
            gmv=round(sum(c['gmv'] for c in mc), 2),
            spend=round(sum(c['spend'] for c in mc), 2),
            incr_orders=round(sum(c['incr_orders'] for c in mc), 1),
            incr_gmv=round(sum(c['incr_gmv'] for c in mc), 2),
            incr_margin=round(sum(c['incr_margin'] for c in mc), 2),
            refunds=sum(c['refunds'] for c in mc),
            new_orders=sum(c['new_orders'] for c in mc),
            sub_orders=sum(c['sub_orders'] for c in mc),
            new_incr=round(sum(c['new_orders'] - c['b_daily_new'] * c['eff_days'] for c in mc), 1),
        )
    # 预算=实付÷消耗率（各市场消耗率88%~94%差异化），取整到$500
    BUDGET_RATE = {'AMZ-US': 0.92, 'AMZ-DE': 0.90, 'AMZ-UK': 0.88,
                   'TT-US': 0.91, 'TT-UK': 0.94, 'ML-MX': 0.86}
    MKT_BUDGET = {m: int(round(mkt_sum[m]['spend'] / BUDGET_RATE[m] / 500) * 500)
                  for m in W.MARKETS}
    total = dict(
        orders=sum(c['orders'] for c in cells),
        gmv=round(sum(c['gmv'] for c in cells), 2),
        spend=round(sum(c['spend'] for c in cells), 2),
        incr_orders=round(sum(c['incr_orders'] for c in cells), 1),
        incr_gmv=round(sum(c['incr_gmv'] for c in cells), 2),
        incr_margin=round(sum(c['incr_margin'] for c in cells), 2),
        refunds=sum(c['refunds'] for c in cells),
        new_orders=sum(c['new_orders'] for c in cells),
        sub_orders=sum(c['sub_orders'] for c in cells),
        new_incr=round(sum(c['new_orders'] - c['b_daily_new'] * c['eff_days'] for c in cells), 1),
    )
    total['roi'] = round(total['incr_margin'] / total['spend'], 2) if total['spend'] else 0
    neg_cells = [c for c in cells if c['incr_orders'] <= 0]

    # ============ 附件01 补贴期订单汇总 ============
    wb = Workbook(); ws = wb.active; ws.title = '补贴期订单汇总'
    rows = []
    for c in cells:
        rows.append([c['sku'], W.SKU_NAME[c['sku']], W.MARKET_NAME[c['market']], c['eff_days'],
                     c['orders'], c['qty'], c['gmv'], c['sub_orders'], c['spend'],
                     c['refunds'], c['new_orders']])
    W.style_sheet(ws,
        ['SKU编码', '商品名称', '渠道市场', '有效补贴天数', '活动期订单数(单)', '活动期件数(件)',
         '活动期GMV(USD)', '其中补贴券订单(单)', '品牌实付补贴(USD)', '退货订单(单)', '新客订单(单)'],
        rows, [10, 18, 15, 12, 14, 12, 14, 16, 16, 12, 12],
        f'棉朵BloomBaby · 双11补贴包{CAMPAIGN}补贴期订单汇总（{CAMP_START}~{CAMP_END}，13SKU×6市场=78单元）',
        notes=['GMV已按2025-10均值汇率折算USD（EUR/USD0.91、GBP/USD1.27、MXN/USD17.32）；'
               '品牌实付补贴=补贴券订单×该SKU平均每单补贴（附件05），各市场合计与附件04实际消耗一致。',
               '新客订单=活动期内首次购买该SKU的订单（平台新客口径）；退货订单为活动期内发生退货的订单数。',
               '有效补贴天数以附件04执行记录为准：TT-UK自11-04、ML-MX自11-08起算。'],
        freeze=4)
    wb.save(os.path.join(ATT, '附件01_补贴期订单汇总.xlsx'))

    # ============ 附件02 基线期订单汇总 ============
    wb = Workbook(); ws = wb.active; ws.title = '基线期订单汇总'
    rows = []
    for c in cells:
        rows.append([c['sku'], W.SKU_NAME[c['sku']], W.MARKET_NAME[c['market']], BASE_DAYS,
                     c['b_daily_orders'], c['b_daily_qty'], c['b_daily_gmv'], c['b_daily_new'],
                     round(c['b_daily_orders'] * BASE_DAYS, 1)])
    W.style_sheet(ws,
        ['SKU编码', '商品名称', '渠道市场', '基线样本天数', '基线日均订单(单)', '基线日均件数(件)',
         '基线日均GMV(USD)', '基线日均新客订单(单)', '基线期总订单(单,28天)'],
        rows, [10, 18, 15, 12, 15, 13, 14, 16, 18],
        f'棉朵BloomBaby · 基线期订单汇总（{BASE_START}~{BASE_END}，活动前28天，无补贴）',
        notes=['基线期=活动前28个自然日，该期间无任何平台补贴活动；日均=28天总量/28，保留2位小数。',
               '基线日均新客订单按该市场自然新客占比折算，用于新客增量参考指标。',
               'GMV口径与附件01一致（USD折算）。'],
        freeze=4)
    wb.save(os.path.join(ATT, '附件02_基线期订单汇总.xlsx'))

    # ============ 附件03 补贴规则与增量口径 ============
    wb = Workbook(); ws = wb.active; ws.title = '增量口径'
    W.style_sheet(ws, ['规则编号', '口径名称', '计算公式/判定', '用途'], [
        ['INC-01', '基线预期订单', '基线日均订单(附件02)×有效补贴天数(附件04)', '增量计算的对照基准'],
        ['INC-02', '增量订单(毛口径)', '活动期订单数(附件01)-基线预期订单', '核心指标，未扣退货'],
        ['INC-03', '增量GMV', '活动期GMV-基线日均GMV×有效补贴天数', '增量规模货币化'],
        ['INC-04', '增量贡献毛利', '增量订单×单件贡献毛利(附件05)', 'ROI分子'],
        ['INC-05', '补贴ROI', 'Σ增量贡献毛利/Σ品牌实付补贴', '补贴效率判定，≥1.0为有效'],
        ['INC-06', '新客订单增量', '活动期新客订单-基线日均新客×有效补贴天数', '参考指标，不计入订单增量'],
        ['INC-07', '无效补贴判定', '增量订单≤0的SKU×市场单元', '列入无效补贴清单'],
        ['INC-08', '有效补贴天数', '以附件04执行记录的实际上线~下线天数为准', 'TT-UK=18天、ML-MX=14天，其余=21天'],
    ], [10, 18, 62, 32],
        f'棉朵BloomBaby · {CAMPAIGN}补贴增量评估口径（INC-01~INC-08）',
        notes=['增量为毛口径：不扣退货；退货订单单列参考。',
               '有效补贴天数按实际上线日计算，TT-UK(11-04)与ML-MX(11-08)晚于统一开场11-01。',
               '补贴ROI分母=品牌实付补贴（已扣除平台分担部分）。'],
        freeze=4)
    ws2 = wb.create_sheet('活动信息')
    W.style_sheet(ws2, ['项目', '内容'], [
        ['活动包', f'{CAMPAIGN} 双11本地补贴包'],
        ['活动窗口', f'{CAMP_START}~{CAMP_END}（21天）'],
        ['覆盖范围', '13个A级主推SKU×6渠道市场=78个评估单元（分层依据见Q4补贴规则方案）'],
        ['基线期', f'{BASE_START}~{BASE_END}（28天，无补贴）'],
        ['补贴形式', '平台券/价格折扣，品牌实付=补贴额×(1-平台分担)'],
        ['评估基准日', '2025-11-24（活动结束后第3日，退货窗口部分开启）'],
        ['预算合计', f"${sum(MKT_BUDGET.values()):,}（品牌实付计划口径）"],
    ], [14, 90], '活动基本信息', freeze=4)
    wb.save(os.path.join(ATT, '附件03_补贴规则与增量口径.xlsx'))

    # ============ 附件04 补贴活动执行记录 ============
    wb = Workbook(); ws = wb.active; ws.title = '执行记录'
    actual = {m: mkt_sum[m]['spend'] for m in W.MARKETS}
    rows = []
    for m in W.MARKETS:
        rate = round(actual[m] / MKT_BUDGET[m] * 100, 1)
        rows.append([W.MARKET_NAME[m], ONLINE_DATE[m], OFFLINE_DATE[m], EFF_DAYS[m],
                     MKT_BUDGET[m], actual[m], f'{rate}%',
                     f"{W.MARKET_PLATFORM_SHARE[m]*100:.0f}%",
                     '达人橱窗仅限白名单' if m == 'TT-UK' else '—'])
    W.style_sheet(ws,
        ['渠道市场', '实际上线日', '下线日', '有效补贴天数', '预算(品牌实付USD)',
         '实际消耗(USD)', '预算消耗率', '平台分担比例', '执行备注'],
        rows, [16, 12, 12, 12, 16, 16, 12, 14, 26],
        f'棉朵BloomBaby · {CAMPAIGN}补贴活动执行记录',
        notes=['实际消耗=Σ附件01各SKU×市场品牌实付补贴（已按市场层校准一致）；',
               'TT-UK因达人橱窗白名单审核延迟，11-04才上线，有效天数18天；',
               'ML-MX西语listing整改，11-08上线，有效天数14天；',
               '预算消耗率=实际消耗/预算；全部市场消耗率<100%无超支。'],
        freeze=4)
    wb.save(os.path.join(ATT, '附件04_补贴活动执行记录.xlsx'))

    # ============ 附件05 SKU主数据 ============
    wb = Workbook(); ws = wb.active; ws.title = 'SKU主数据'
    rows = []
    for s in CAMPAIGN_SKUS:
        e = W.SKU_ECON[s]
        rows.append([s, e['name'], e['cat1'], e['lifecycle'], e['price'], e['cost'],
                     W.contrib_amount(s), f"{W.contrib_margin(s)*100:.1f}%",
                     W.unit_subsidy_cap(s), AVG_SUBSIDY[s], e['weekly']])
    W.style_sheet(ws,
        ['SKU编码', '商品名称', '一级类目', '生命周期', '建议零售价(USD)', '采购成本(USD)',
         '单件贡献毛利(USD)', '贡献毛利率', '单件补贴上限(USD)', '平均每补贴订单实付(USD)', '周均销量(件)'],
        rows, [10, 18, 9, 9, 13, 12, 14, 10, 15, 20, 12],
        '补贴评估用SKU主数据（13个A级主推SKU，2025-10-31快照）',
        notes=['单件贡献毛利=售价×(1-15%佣金)-成本-头程；贡献毛利率=贡献毛利/售价。',
               '单件补贴上限=贡献毛利-售价×18%（大件另受8%约束，本批SKU均非大件）。',
               '平均每补贴订单实付=单件补贴上限×55%封顶$5，用于补贴消耗分摊。'],
        freeze=4)
    wb.save(os.path.join(ATT, '附件05_SKU主数据.xlsx'))

    # ============ derived.json ============
    sku_sum = {}
    for s in CAMPAIGN_SKUS:
        sc = [c for c in cells if c['sku'] == s]
        sku_sum[s] = dict(
            orders=sum(c['orders'] for c in sc),
            gmv=round(sum(c['gmv'] for c in sc), 2),
            spend=round(sum(c['spend'] for c in sc), 2),
            incr_orders=round(sum(c['incr_orders'] for c in sc), 1),
            incr_gmv=round(sum(c['incr_gmv'] for c in sc), 2),
            incr_margin=round(sum(c['incr_margin'] for c in sc), 2),
            new_incr=round(sum(c['new_orders'] - c['b_daily_new'] * c['eff_days'] for c in sc), 1),
            cells=len(sc), neg=sum(1 for c in sc if c['incr_orders'] <= 0),
        )
        sku_sum[s]['roi'] = round(sku_sum[s]['incr_margin'] / sku_sum[s]['spend'], 2) if sku_sum[s]['spend'] else 0
    derived = dict(
        campaign=CAMPAIGN, window=[CAMP_START, CAMP_END], base_window=[BASE_START, BASE_END],
        eff_days=EFF_DAYS, online=ONLINE_DATE,
        cells=[{k: c[k] for k in ['sku', 'market', 'eff_days', 'b_daily_orders', 'b_daily_qty',
                                  'b_daily_gmv', 'b_daily_new', 'orders', 'qty', 'gmv', 'sub_orders',
                                  'spend', 'refunds', 'new_orders', 'incr_orders', 'incr_gmv',
                                  'incr_margin', 'contrib', 'expected']} for c in cells],
        mkt_sum=mkt_sum, sku_sum=sku_sum, total=total,
        neg_cells=[{'sku': c['sku'], 'market': c['market'], 'orders': c['orders'],
                    'expected': c['expected'], 'incr_orders': c['incr_orders'],
                    'incr_gmv': c['incr_gmv'], 'spend': c['spend']} for c in neg_cells],
        market_budget=MKT_BUDGET, avg_subsidy=AVG_SUBSIDY,
    )
    json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'),
              ensure_ascii=False, indent=1, default=str)
    print('cells:', len(cells), 'neg:', len(neg_cells))
    print('total:', total)
    print('mkt spend:', {m: mkt_sum[m]['spend'] for m in W.MARKETS})
    print('neg cells:', [(c['sku'], c['market'], c['incr_orders']) for c in neg_cells])
    print('sku roi:', {s: sku_sum[s]['roi'] for s in CAMPAIGN_SKUS})


if __name__ == '__main__':
    main()
