#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056070724751119 · 本地补贴与活动工作流/设计本地补贴规则
场景：棉朵BloomBaby Q4双11+黑五前，设计统一本地补贴规则体系。
基准日 2025-10-28。产出：attachments 5份 + tmp/derived.json（分层/预算分配判定结果）
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave42_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056070724751119'
ATT = os.path.join(BASE, 'attachments'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============================================================
# 规则引擎（与 golden LB-01~LB-12 一一对应）
# ============================================================
MARGIN_GATE = 0.35      # LB-03 贡献毛利率准入
ROI_GATE = 1.0          # LB-08 上期补贴ROI准入
COVER_WEEKS = 2.0       # LB-07 可售库存≥周均销量×2
A_MARGIN = 0.45         # A级主推：贡献毛利率≥45%
A_ROI = 1.5             # A级主推：上期ROI≥1.5
BIG_KG = 3.0            # 大件判定（F-04）
BIG_CAP_PCT = 0.08      # F-04 大件单件补贴≤售价8%
FLOOR_PCT = 0.18        # F-01 补贴后贡献毛利≥售价18%
ORDER_CAP = 30.0        # F-03 单笔订单补贴≤$30
PLATFORM_FEE = W.PLATFORM_FEE

TOTAL_BUDGET = 180000.0
# 市场预算上限合计205,000>总盘：上限为约束而非分配额，分配结果才有区分度
MARKET_CAP = {'AMZ-US': 60000, 'AMZ-DE': 35000, 'AMZ-UK': 25000,
              'TT-US': 38000, 'TT-UK': 22000, 'ML-MX': 25000}


def big_item(sku):
    return W.SKU_ECON[sku]['weight'] >= BIG_KG


def seasonal_tail(sku):
    e = W.SKU_ECON[sku]
    return e['lifecycle'] == '季节性' and e['aging'] == '高'


def unit_cap(sku):
    """单件补贴上限 = min(贡献毛利−售价×18%, 大件时售价×8%)"""
    cap = W.unit_subsidy_cap(sku)
    if big_item(sku):
        cap = min(cap, W.r2(W.SKU_ECON[sku]['price'] * BIG_CAP_PCT))
    return cap


def screen_sku(sku):
    """返回 (层级, 排除原因列表, 判定明细)。层级: A/B/C。"""
    e = W.SKU_ECON[sku]
    fails = []
    m = W.contrib_margin(sku)
    roi = W.SUMMER_ROI.get(sku)
    cov = W.avail_total(sku) / e['weekly'] if e['weekly'] else 0.0
    if m < MARGIN_GATE:
        fails.append(f'LB-03贡献毛利率{m*100:.1f}%<35%')
    if seasonal_tail(sku):
        fails.append('LB-06季节性+高库龄风险(季末尾货)')
    if roi is not None and roi < ROI_GATE:
        fails.append(f'LB-08上期补贴ROI={roi}<1.0')
    if cov < COVER_WEEKS:
        fails.append(f'LB-07可售{W.avail_total(sku)}件<周均销量{e["weekly"]}×2')
    if fails:
        return 'C', fails, dict(margin=m, roi=roi, cov=cov)
    is_a = (m >= A_MARGIN) and (roi is not None and roi >= A_ROI)
    return ('A' if is_a else 'B'), [], dict(margin=m, roi=roi, cov=cov)


def allocate_budget():
    """总盘按上期各市场实付占比初分；超cap截断，余量迭代补足至多20轮；
    最终零头给未达cap中占比最大者。返回 {market: usd_int}，合计=180000。"""
    total_spend = sum(W.SUMMER_MARKET_SPEND.values())
    weights = {m: W.SUMMER_MARKET_SPEND[m] / total_spend for m in W.MARKETS}
    alloc = {m: 0.0 for m in W.MARKETS}
    remaining = float(TOTAL_BUDGET)
    active = set(W.MARKETS)
    for _ in range(20):
        wsum = sum(weights[m] for m in active)
        if wsum <= 0 or remaining <= 0:
            break
        progressed = False
        for m in list(active):
            share = remaining * weights[m] / wsum
            room = MARKET_CAP[m] - alloc[m]
            give = min(share, room)
            alloc[m] += give
            progressed = True
        # 本轮后检查是否有市场触顶
        capped_now = {m for m in active if alloc[m] >= MARKET_CAP[m] - 1e-6}
        for m in capped_now:
            active.discard(m)
        new_remaining = TOTAL_BUDGET - sum(alloc.values())
        if abs(new_remaining - remaining) < 1e-6 and not capped_now:
            break
        remaining = new_remaining
        if not active:
            break
    # 整数化：floor后把零头补给未达cap且上期占比最大的市场
    int_alloc = {m: int(alloc[m]) for m in W.MARKETS}
    diff = int(round(TOTAL_BUDGET)) - sum(int_alloc.values())
    if diff > 0:
        cands = [m for m in W.MARKETS if int_alloc[m] < MARKET_CAP[m]]
        cands.sort(key=lambda m: -weights[m])
        for m in cands:
            add = min(diff, MARKET_CAP[m] - int_alloc[m])
            int_alloc[m] += add
            diff -= add
            if diff <= 0:
                break
    elif diff < 0:
        # 浮点误差兜底：从占比最大且未触底市场逐个减1
        cands = sorted(W.MARKETS, key=lambda m: -weights[m])
        i = 0
        while diff < 0 and i < 1000:
            m = cands[i % len(cands)]
            if int_alloc[m] > 0:
                int_alloc[m] -= 1
                diff += 1
            i += 1
    return int_alloc


def main():
    # ---------- 分层判定 ----------
    tiers = {}
    for sku in W.SKU_ORDER:
        tier, fails, det = screen_sku(sku)
        tiers[sku] = dict(tier=tier, fails=fails, **det,
                          cap=unit_cap(sku), avail=W.avail_total(sku),
                          weekly=W.SKU_ECON[sku]['weekly'],
                          big=big_item(sku))
    nA = sum(1 for v in tiers.values() if v['tier'] == 'A')
    nB = sum(1 for v in tiers.values() if v['tier'] == 'B')
    nC = sum(1 for v in tiers.values() if v['tier'] == 'C')
    # ---------- 预算分配 ----------
    alloc = allocate_budget()

    # ============ 附件01 渠道市场与平台补贴政策 ============
    wb = Workbook(); ws = wb.active; ws.title = '平台补贴政策'
    W.style_sheet(ws,
        ['渠道市场', '币种', '平台补贴形式', '平台分担比例', '报名门槛', '结算与核销口径', '备注'],
        [
         ['Amazon US', 'USD', '价格折扣/优惠券', '30%', '品类在售≥60天+毛利≥25%', '核销后T+14对账', '自营+VC均可报名'],
         ['Amazon DE', 'EUR', '秒杀/优惠券', '25%', '欧盟合规在架≥30天', '核销后T+14对账', '需GPSR合规文件'],
         ['Amazon UK', 'GBP', '秒杀/优惠券', '25%', '英国合规在架≥30天', '核销后T+14对账', '与DE政策同源'],
         ['TikTok Shop US', 'USD', '平台券/免运费', '35%', '店铺评分≥4.0', '核销后T+7对账', '品牌自播+达人橱窗均可'],
         ['TikTok Shop UK', 'GBP', '平台券', '35%', '店铺评分≥4.0', '核销后T+7对账', '达人橱窗仅限白名单SKU'],
         ['MercadoLibre MX', 'MXN', '联合折扣(seller funded部分平台补10%)', '10%', '西语listing完整度≥90%', '核销后T+15对账', '西语市场价格敏感，折扣深度建议≤15%'],
        ], [16, 7, 34, 12, 30, 20, 34],
        '棉朵BloomBaby · 六大渠道市场平台补贴政策（2025Q4报名期适用）',
        notes=['平台分担比例=平台承担补贴额的比例；品牌实付补贴=补贴总额×(1-平台分担比例)，'
               '预算口径一律按品牌实付USD计（汇率锚点：USD/CNY7.10、EUR/CNY7.80、MXN/CNY0.41、GBP/USD1.27）。',
               '同一SKU在同一市场同一活动期只允许报名一种补贴形式，不得叠加店铺券（风控红线见附件05）。'],
        freeze=4)
    wb.save(os.path.join(ATT, '附件01_渠道市场与平台补贴政策.xlsx'))

    # ============ 附件02 补贴SKU池与毛利数据 ============
    wb = Workbook(); ws = wb.active; ws.title = 'SKU经济数据'
    rows = []
    for sku in W.SKU_ORDER:
        e = W.SKU_ECON[sku]
        rows.append([sku, e['name'], e['cat1'], e['lifecycle'], e['price'], e['cost'],
                     f"{PLATFORM_FEE:.0%}", e['headway'], W.contrib_amount(sku),
                     f"{W.contrib_margin(sku)*100:.1f}%", unit_cap(sku),
                     W.avail_total(sku), e['weekly'], e['aging'],
                     '是' if big_item(sku) else '否'])
    W.style_sheet(ws,
        ['SKU编码', '商品名称', '一级类目', '生命周期', '建议零售价(USD)', '采购成本(USD)',
         '平台佣金率', '单件头程(USD)', '单件贡献毛利(USD)', '贡献毛利率', '单件补贴上限(USD)',
         '可售库存合计(件)', '周均销量(件)', '库龄风险', '是否大件(≥3.0kg)'],
        rows, [10, 18, 9, 9, 13, 12, 11, 11, 14, 10, 15, 15, 12, 9, 14],
        '棉朵BloomBaby · 补贴SKU池经济数据（2025-10-31快照）',
        notes=['口径：单件贡献毛利=建议零售价×(1-平台佣金率15%)-采购成本-单件头程；'
               '贡献毛利率=单件贡献毛利/建议零售价。',
               '单件补贴上限=单件贡献毛利-建议零售价×18%（即补贴后贡献毛利不低于原售价18%，财务红线F-01）；'
               '大件(≥3.0kg)另受售价8%上限约束(F-04)，取两者较小值。',
               '可售库存合计=杭州仓+FBA美西+FBA欧洲+墨西哥海外仓，在途不计；数据源自库存快照2025-10-31。',
               'TK-Xmas圣诞主题积木快照无库存记录，可售按0计。'],
        freeze=4)
    ws2 = wb.create_sheet('口径说明')
    W.style_sheet(ws2, ['项目', '说明'], [
        ['数据基准', 'SKU经济数据为2025-10-31快照；周均销量为近90天周均（库存快照口径）。'],
        ['贡献毛利口径', '售价×(1-15%平台佣金)-采购成本-单件头程；佣金率15%为全渠道统一估算口径。'],
        ['补贴上限口径', '单件补贴上限=min(贡献毛利-售价×18%, 大件时售价×8%)；这是单件维度上限，订单级上限见附件04 F-03。'],
        ['库存口径', '可售库存合计不含在途；快照未收录SKU按可售0处理。'],
        ['噪声说明', '库龄风险=高仅表示结构性库龄风险，不直接等同清仓；清仓判定以库龄>180天占比≥16%为准（见附件04 F-06说明）。'],
    ], [16, 100], '口径说明', freeze=4)
    wb.save(os.path.join(ATT, '附件02_补贴SKU池与毛利数据.xlsx'))

    # ============ 附件03 上期补贴活动绩效 ============
    wb = Workbook(); ws = wb.active; ws.title = 'SKU绩效'
    rows = []
    for sku in W.SKU_ORDER:
        spend = W.SUMMER_SPEND[sku]
        roi = W.SUMMER_ROI[sku]
        incr_margin = round(spend * roi, 2)
        incr_orders = max(1, round(incr_margin / W.contrib_amount(sku)))
        sub_orders = max(1, round(spend / max(0.5, min(W.unit_subsidy_cap(sku) * 0.55, 6.0))))
        rows.append([sku, W.SKU_NAME[sku], spend, sub_orders, incr_orders,
                     incr_margin, f'{roi:.2f}'])
    W.style_sheet(ws,
        ['SKU编码', '商品名称', '品牌实付补贴消耗(USD)', '补贴订单数(单)', '增量订单数(单)',
         '增量贡献毛利(USD)', '补贴ROI'],
        rows, [10, 18, 18, 14, 14, 18, 10],
        '棉朵BloomBaby · 上期补贴包SUB-2025-SUMMER分SKU绩效（2025-07-15~09-15，复盘导出2025-09-30）',
        notes=['补贴ROI=增量贡献毛利/品牌实付补贴消耗；增量口径=补贴期实际订单-基线预期订单（基线=活动前28天日均×有效天数）。',
               '增量贡献毛利=增量订单×单件贡献毛利(附件02口径)；增量订单数由增量贡献毛利反推并取整。',
               'ROI<1.0表示补贴投入未覆盖增量毛利，为本期准入排除依据（LB-08）。'],
        freeze=4)
    ws2 = wb.create_sheet('市场汇总')
    tot = sum(W.SUMMER_MARKET_SPEND.values())
    W.style_sheet(ws2, ['渠道市场', '品牌实付补贴消耗(USD)', '占比', '上期补贴GMV(USD)', '上期补贴订单(单)'],
        [[m, W.SUMMER_MARKET_SPEND[m], f'{W.SUMMER_MARKET_SPEND[m]/tot*100:.1f}%',
          {'AMZ-US': 486000, 'AMZ-DE': 214000, 'AMZ-UK': 158000, 'TT-US': 402000, 'TT-UK': 121000, 'ML-MX': 133000}[m],
          {'AMZ-US': 52100, 'AMZ-DE': 24600, 'AMZ-UK': 18900, 'TT-US': 43800, 'TT-UK': 15200, 'ML-MX': 14900}[m]]
         for m in W.MARKETS],
        [16, 20, 8, 18, 16],
        '上期补贴包分市场汇总（预算分配基准）',
        notes=['占比=该市场实付/六市场合计；本期预算分配以此占比为初分基准（LB-10）。',
               '上期补贴GMV/订单为平台后台口径汇总值，仅供参考，不参与本期规则计算。'],
        freeze=4)
    wb.save(os.path.join(ATT, '附件03_上期补贴活动绩效.xlsx'))

    # ============ 附件04 预算总盘与财务约束 ============
    wb = Workbook(); ws = wb.active; ws.title = '预算总盘'
    W.style_sheet(ws, ['渠道市场', '本期预算上限(USD)', '上限占总盘', '说明'],
        [[m, MARKET_CAP[m], f'{MARKET_CAP[m]/TOTAL_BUDGET*100:.1f}%',
          {'AMZ-US': '北美第一大盘，双11+黑五双活动合并预算',
           'AMZ-DE': '欧洲放量期，GPSR合规成本已摊入',
           'AMZ-UK': '脱欧后独立核算，预算从紧',
           'TT-US': '达人直播联动，平台分担最高35%',
           'TT-UK': '盘子最小，达人橱窗白名单限制',
           'ML-MX': '平台分担仅10%，西语价格敏感'}[m]]
         for m in W.MARKETS] +
        [['合计', int(TOTAL_BUDGET), '100%', '双11(11-08~21)+黑五(11-28~12-02)两活动合并预算，品牌实付口径']],
        [16, 16, 12, 60],
        '棉朵BloomBaby · Q4本地补贴预算总盘（2025-10-28 财务批复）',
        notes=['预算口径=品牌实付USD（平台分担部分由平台承担，不占用本预算）；'
               '单市场预算上限为硬约束，分配方案不得超限。'],
        freeze=4)
    ws2 = wb.create_sheet('财务红线')
    W.style_sheet(ws2, ['规则编号', '红线内容', '判定口径'], [
        ['F-01', '单件补贴后贡献毛利≥建议零售价×18%', '单件补贴≤单件贡献毛利-售价×18%（即附件02单件补贴上限列）'],
        ['F-02', '补贴后售价不得低于采购成本+单件头程+平台佣金', '补贴后售价=售价-单件补贴；低于成本线即亏本，禁止'],
        ['F-03', '单笔订单补贴金额≤$30', '订单级补贴=单件补贴×件数，超限订单按$30封顶或拆分'],
        ['F-04', '大件(单件≥3.0kg)单件补贴≤售价×8%', '与F-01取较小值；大件补贴深度受限'],
        ['F-05', '季节尾货不补', '生命周期=季节性且库龄风险=高的SKU不参与补贴'],
        ['F-06', '清仓SKU不补', '库龄>180天占比≥16%的SKU视为清仓品，不参与补贴'],
        ['F-07', '补贴依赖红线', '单市场补贴订单占总订单比例>45%触发复核，防止自然需求被补贴替代'],
        ['F-08', '预算硬约束', '各市场实付消耗不得超附件04预算上限；预计结算超限须提前报备'],
    ], [10, 44, 70],
        '财务红线（F-2025Q4版，所有补贴方案必须同时满足）', freeze=4)
    wb.save(os.path.join(ATT, '附件04_补贴预算总盘与财务约束.xlsx'))

    # ============ 附件05 审批与风控要求 ============
    wb = Workbook(); ws = wb.active; ws.title = '审批流程'
    W.style_sheet(ws, ['环节', '责任角色', '审批内容', '时限'], [
        ['L1 方案拟定', '海外运营中心·补贴策略专员', '按本规则方案输出SKU分层、市场预算分配、补贴形式建议', 'T-7天(活动前7日)'],
        ['L2 渠道复核', '各渠道负责人(US/DE/UK/TT/ML)', '核对市场政策门槛、平台分担比例、listing合规', 'T-5天'],
        ['L3 财务复核', '财务BP', '核对预算分配合计=总盘、单市场≤上限、F-01~F-08红线', 'T-3天'],
        ['L4 预算会签', '品牌副总裁', '单市场预算>总盘30%时须总裁办会签；常规方案副总裁审批', 'T-2天'],
        ['L5 执行与核销', '渠道运营执行', '按平台报名窗口提交，活动期监控消耗(见监控口径)', '活动期每日'],
        ['L6 复盘评估', '补贴策略专员', '活动结束7日内出增量评估报告(增量订单/GMV/ROI口径见附件03)', 'T+7天'],
    ], [14, 30, 62, 18],
        '棉朵BloomBaby · 本地补贴审批与执行流程（2025Q4版）', freeze=4)
    ws2 = wb.create_sheet('风控红线')
    W.style_sheet(ws2, ['红线', '内容', '违规处理'], [
        ['虚假原价', '不得虚构划线价/原价，补贴前售价须有真实成交记录', '平台判定虚假促销，冻结补贴资格90天+渠道罚款'],
        ['叠加滥用', '补贴券与店铺券/达人券不得叠加，每单限用1张', '超额部分平台拒付，计入违规记录'],
        ['站外导流', '不得借补贴名义导流至WhatsApp/独立站规避平台佣金', '渠道违规扣分，情节严重清退'],
        ['类目限制', '二类医疗器械(TP-02)补贴仅限自营店挂车，不得经达人橱窗', '违规链接立即下架+申诉期冻结'],
        ['价格一致性', '同一SKU同一市场补贴价不得低于其他在售渠道到手价(串价)', '平台价格比对自动拦截，需人工复核'],
    ], [12, 70, 50], '风控红线', freeze=4)
    wb.save(os.path.join(ATT, '附件05_审批与风控要求.xlsx'))

    # ============ derived.json ============
    derived = dict(
        tiers={s: {k: v[k] for k in ['tier', 'fails', 'margin', 'roi', 'cov', 'cap', 'avail', 'weekly', 'big']}
               for s, v in tiers.items()},
        tier_counts=dict(A=nA, B=nB, C=nC),
        budget=dict(total=int(TOTAL_BUDGET), caps=MARKET_CAP, alloc=alloc,
                    summer_share={m: round(W.SUMMER_MARKET_SPEND[m] / sum(W.SUMMER_MARKET_SPEND.values()), 4)
                                  for m in W.MARKETS}),
        big_caps={s: unit_cap(s) for s in W.SKU_ORDER if tiers[s]['big']},
    )
    json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'),
              ensure_ascii=False, indent=1, default=str)
    print('tiers A/B/C:', nA, nB, nC)
    print('A:', [s for s in W.SKU_ORDER if tiers[s]['tier'] == 'A'])
    print('B:', [s for s in W.SKU_ORDER if tiers[s]['tier'] == 'B'])
    print('C:', [(s, tiers[s]['fails']) for s in W.SKU_ORDER if tiers[s]['tier'] == 'C'])
    print('alloc:', alloc, 'sum:', sum(alloc.values()))
    print('US share:', alloc['AMZ-US'] / 180000)


if __name__ == '__main__':
    main()
