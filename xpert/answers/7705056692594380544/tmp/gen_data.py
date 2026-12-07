#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056692594380544 · 本地补贴与活动工作流/监控补贴预算消耗
场景：棉朵BloomBaby 黑五补贴包SUB-2025-1124(2025-11-24~12-02,9天)进行中，
截至2025-12-01(已过8天)出预算消耗监控日报。6市场×8天=48条日消耗记录。
产出：attachments 4份 + tmp/derived.json（监控判定结果，引擎口径）
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave42_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056692594380544'
ATT = os.path.join(BASE, 'attachments'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(TMP, exist_ok=True)

CAMPAIGN = 'SUB-2025-1124'
DAYS = ['2025-11-24', '2025-11-25', '2025-11-26', '2025-11-27',
        '2025-11-28', '2025-11-29', '2025-11-30', '2025-12-01', '2025-12-02']
ELAPSED = 8          # 截至12-01已过8天
TOTAL_DAYS = 9
REPORT_DATE = '2025-12-01'

# 预算(品牌实付USD)与日计划曲线占比（合计100%，尾差计入最后一日）
BUDGET = {'AMZ-US': 45000, 'AMZ-DE': 24000, 'AMZ-UK': 18000,
          'TT-US': 26000, 'TT-UK': 15000, 'ML-MX': 16000}
PLAN_PCT = [12, 12, 11, 11, 11, 11, 11, 11, 10]   # % of budget per day

# 实际日消耗(USD，已过8天) —— 设计目标：
# US正常 / DE黄色(预计+5.9%) / UK红色(预计+11.9%) / TTUS正常 /
# TTUK超支预警(累计>预算) / MLMX正常+消化不足(预计-20.7%)
ACTUAL = {
 'AMZ-US': [5100, 5050, 5080, 5020, 5060, 5040, 5090, 5060],
 'AMZ-DE': [2900, 2950, 2850, 2850, 2850, 2850, 2850, 2850],
 'AMZ-UK': [2200, 2150, 2180, 2200, 2220, 2240, 2350, 2360],
 'TT-US':  [2950, 2900, 2920, 2880, 2940, 2910, 2960, 2840],
 'TT-UK':  [1400, 1600, 1800, 2000, 2200, 2400, 2600, 2700],
 'ML-MX':  [1500, 1480, 1460, 1440, 1420, 1400, 1380, 1200],
}
# 分SKU消耗权重（5个耗材/喂养主推SKU，合计1.0）
SKU_WEIGHTS = {'NB-DB01': 0.30, 'NB-DB02': 0.25, 'FW-80': 0.15, 'BF-150': 0.18, 'CM-50': 0.12}
SKU_SCOPE = list(SKU_WEIGHTS.keys())

# 监控阈值（MON-05~MON-10）
YELLOW_LO, YELLOW_HI = 1.03, 1.08     # 预计结算/预算区间→黄色
RED_LINE = 1.08                        # >此值→红色
UNDER_SPEND = 0.90                     # 预计结算/预算<此值→消化不足备注
SPIKE_MULT = 1.5                       # 单日>当日计划×1.5→单日超耗标记


def plan_daily(m):
    """返回该市场9天计划消耗(USD,整数，尾差入最后一日)。"""
    b = BUDGET[m]
    vals = [round(b * p / 100) for p in PLAN_PCT]
    vals[-1] = b - sum(vals[:-1])
    return vals


def monitor(m):
    """单市场监控判定。"""
    plan = plan_daily(m)
    act = ACTUAL[m]
    cum_plan = sum(plan[:ELAPSED])
    cum_act = sum(act)
    rate = cum_act / BUDGET[m]
    prog = cum_plan / BUDGET[m]
    proj = cum_act / ELAPSED * TOTAL_DAYS
    proj_ratio = proj / BUDGET[m]
    # 状态判定（优先级：超支>红色>黄色>正常）
    flags = []
    if cum_act > BUDGET[m]:
        status = '超支预警'
    elif proj_ratio > RED_LINE:
        status = '红色预警'
    elif proj_ratio > YELLOW_LO:
        status = '黄色预警'
    else:
        status = '正常'
    # 备注标记
    if proj_ratio < UNDER_SPEND:
        flags.append('消化不足')
    for i in range(ELAPSED):
        if act[i] > plan[i] * SPIKE_MULT:
            flags.append(f'单日超耗{DAYS[i]}')
            break
    return dict(market=m, budget=BUDGET[m], plan=plan, act=act,
                cum_plan=cum_plan, cum_act=cum_act, rate=rate, prog=prog,
                proj=proj, proj_ratio=proj_ratio, status=status,
                flags=flags, remain=BUDGET[m] - cum_act)


def sku_split(total):
    """整数拆分：前4个SKU按权重round，CM-50取尾差。"""
    keys = SKU_SCOPE[:-1]
    out = {}
    acc = 0
    for k in keys:
        out[k] = int(round(total * SKU_WEIGHTS[k]))
        acc += out[k]
    out[SKU_SCOPE[-1]] = int(total) - acc
    return out


def main():
    results = {m: monitor(m) for m in W.MARKETS}
    # 分SKU×市场累计消耗（用于附件02第二表）
    sku_mkt = {}
    for m in W.MARKETS:
        for s in SKU_SCOPE:
            sku_mkt[(m, s)] = 0
        for i in range(ELAPSED):
            split = sku_split(results[m]['act'][i])
            for s in SKU_SCOPE:
                sku_mkt[(m, s)] += split[s]

    # ============ 附件01 补贴预算与日计划 ============
    wb = Workbook(); ws = wb.active; ws.title = '预算总览'
    total_budget = sum(BUDGET.values())
    W.style_sheet(ws, ['渠道市场', '预算(品牌实付USD)', '占总盘', '平台分担比例', '负责运营', '状态(截至12-01)'], [
        ['Amazon US', 45000, f'{45000/total_budget*100:.1f}%', '30%', '陈晨(北美组)', '正常'],
        ['Amazon DE', 24000, f'{24000/total_budget*100:.1f}%', '25%', '李薇(欧洲组)', '黄色预警'],
        ['Amazon UK', 18000, f'{18000/total_budget*100:.1f}%', '25%', '李薇(欧洲组)', '红色预警'],
        ['TikTok Shop US', 26000, f'{26000/total_budget*100:.1f}%', '35%', '王杰(直播组)', '正常'],
        ['TikTok Shop UK', 15000, f'{15000/total_budget*100:.1f}%', '35%', '王杰(直播组)', '超支预警'],
        ['MercadoLibre MX', 16000, f'{16000/total_budget*100:.1f}%', '10%', '赵敏(拉美组)', '正常·消化不足'],
        ['合计', total_budget, '100%', '—', '—', '—'],
    ], [16, 16, 9, 14, 16, 18],
        f'棉朵BloomBaby · 黑五补贴包{CAMPAIGN}预算总览（2025-11-24~12-02，9天）',
        notes=['预算口径=品牌实付USD；平台分担比例见附件04，各市场实付=补贴额×(1-分担)。',
               '日计划按预算曲线[12,12,11,11,11,11,11,11,10]%均摊，尾差计入12-02最后一日。',
               '状态列为截至2025-12-01的监控快照，详见附件02台账与附件03阈值。'],
        freeze=4)
    ws2 = wb.create_sheet('日计划曲线')
    rows = []
    for m in W.MARKETS:
        p = plan_daily(m)
        for i, d in enumerate(DAYS):
            rows.append([W.MARKET_NAME[m], d, i + 1, PLAN_PCT[i], p[i],
                         round(p[i] / BUDGET[m] * 100, 1)])
    W.style_sheet(ws2, ['渠道市场', '日期', '第几天', '计划占比%', '计划消耗(USD)', '当日计划/预算%'],
        rows, [16, 12, 8, 11, 14, 14],
        '分市场每日计划消耗（计划消耗=预算×当日占比，尾差入最后一日）',
        notes=['计划曲线前高后低：双11余热+黑五前蓄水集中在前6天，末两日收尾。',
               '12-02为活动最后一日计划占比10%。'], freeze=4)
    wb.save(os.path.join(ATT, '附件01_补贴预算与日计划.xlsx'))

    # ============ 附件02 每日补贴消耗台账 ============
    wb = Workbook(); ws = wb.active; ws.title = '日消耗台账'
    rows = []
    for m in W.MARKETS:
        for i in range(ELAPSED):
            plan_i = plan_daily(m)[i]
            act_i = ACTUAL[m][i]
            rows.append([W.MARKET_NAME[m], DAYS[i], i + 1, plan_i, act_i,
                         round(act_i / plan_i * 100, 1) if plan_i else 0,
                         '超' if act_i > plan_i * SPIKE_MULT else ''])
    W.style_sheet(ws, ['渠道市场', '日期', '第几天', '当日计划(USD)', '当日实际(USD)',
                       '实际/计划%', '单日超耗标记'],
        rows, [16, 12, 8, 13, 13, 11, 12],
        f'分市场每日补贴实付消耗台账（{DAYS[0]}~{DAYS[ELAPSED-1]}，品牌实付USD）',
        notes=['实际消耗为平台券核销+卖家券实付的合计口径（品牌实付部分）。',
               '单日超耗标记=当日实际>当日计划×1.5（MON-09），仅作关注标记不改变预算状态。',
               '12-02(第9天)尚未发生，不在台账内。'],
        freeze=4, warn_col=7, warn_rows={i for i, r in enumerate(rows, 1) if r[6] == '超'})
    ws2 = wb.create_sheet('分SKU消耗分布')
    rows = []
    for m in W.MARKETS:
        for s in SKU_SCOPE:
            rows.append([W.MARKET_NAME[m], s, W.SKU_NAME.get(s, ''),
                         sku_mkt[(m, s)],
                         round(sku_mkt[(m, s)] / results[m]['cum_act'] * 100, 1) if results[m]['cum_act'] else 0])
    W.style_sheet(ws2, ['渠道市场', 'SKU编码', '商品名称', '累计实付补贴(USD)', '占该市场消耗%'],
        rows, [16, 10, 18, 16, 13],
        '分市场×SKU累计补贴消耗（截至12-01，按SKU补贴订单权重分摊）',
        notes=['分摊口径：各市场每日消耗按SKU补贴订单占比[NB-DB01 30%/NB-DB02 25%/FW-80 15%/BF-150 18%/CM-50 12%]分配，尾差计入CM-50。',
               '本期补贴对象为5个耗材/喂养主推SKU；大件与低毛利SKU不参与（见Q4补贴规则方案）。'],
        freeze=4)
    wb.save(os.path.join(ATT, '附件02_每日补贴消耗台账.xlsx'))

    # ============ 附件03 监控规则与预警阈值 ============
    wb = Workbook(); ws = wb.active; ws.title = '监控规则'
    W.style_sheet(ws, ['规则编号', '指标/规则', '计算口径', '阈值与动作'], [
        ['MON-01', '预算口径', '品牌实付USD=补贴额×(1-平台分担)；平台分担部分不占预算', '与附件04分担比例一致'],
        ['MON-02', '计划进度', '截至当日计划消耗累计/市场总预算', '参照基准，非预警项'],
        ['MON-03', '消耗率', '累计实付/市场总预算', '参照指标'],
        ['MON-04', '预计结算消耗', '累计实付÷已过天数×活动总天数(线性run-rate)', '核心预测指标'],
        ['MON-05', '黄色预警', '预计结算/预算∈(103%,108%]', '当日复核券有效期与叠加规则，关注消耗加速'],
        ['MON-06', '红色预警', '预计结算/预算>108%', '暂停非核心SKU补贴或降档，24h内上报'],
        ['MON-07', '超支预警', '累计实付>市场总预算', '最高优先级：立即暂停该市场补贴并上报财务'],
        ['MON-08', '正常', '预计结算/预算≤103%', '常规监控'],
        ['MON-09', '单日超耗标记', '当日实际>当日计划×1.5', '标记关注当日复核，不改变预算状态'],
        ['MON-10', '消化不足备注', '预计结算/预算<90%', '备注关注：预算闲置，评估追加SKU或降档'],
        ['MON-11', '状态优先级', '超支预警>红色预警>黄色预警>正常；消化不足/单日超耗为备注标记', '同市场多信号取最高级'],
    ], [10, 20, 56, 56],
        f'棉朵BloomBaby · 补贴预算消耗监控规则（MON-01~MON-11，{CAMPAIGN}适用）',
        notes=['预计结算为线性run-rate口径：已过8天按日均外推至9天；',
               '预算为计划口径非平台硬上限——平台券+卖家券并行时实付可超计划，故设MON-07硬阈值；',
               '活动总天数9天(11-24~12-02)，监控报告日12-01已过8天。'],
        freeze=4)
    wb.save(os.path.join(ATT, '附件03_监控规则与预警阈值.xlsx'))

    # ============ 附件04 活动与市场信息 ============
    wb = Workbook(); ws = wb.active; ws.title = '活动信息'
    W.style_sheet(ws, ['项目', '内容'], [
        ['活动包', f'{CAMPAIGN} 黑五本地补贴包'],
        ['活动窗口', '2025-11-24 ~ 2025-12-02（9天）'],
        ['监控报告日', '2025-12-01（已过8天，剩余1天）'],
        ['补贴对象', '5个SKU：NB-DB01纸尿裤日用/NB-DB02纸尿裤夜用/FW-80湿巾/BF-150奶瓶/CM-50护臀膏'],
        ['补贴形式', '平台券+卖家直降并行；平台券由平台分担10%~35%'],
        ['预算总盘', f'${total_budget:,}（品牌实付USD，六市场合计）'],
        ['汇率口径', 'EUR/USD0.91、GBP/USD1.27、MXN/USD17.32（2025-10均值）'],
    ], [16, 100], '活动基本信息', freeze=4)
    ws2 = wb.create_sheet('市场与负责人')
    W.style_sheet(ws2, ['渠道市场', '币种', '平台分担比例', '负责运营', '履约仓', '备注'], [
        ['Amazon US', 'USD', '30%', '陈晨(北美组)', 'FBA美西', '双11余热承接'],
        ['Amazon DE', 'EUR', '25%', '李薇(欧洲组)', 'FBA欧洲', '秒杀坑位已锁定'],
        ['Amazon UK', 'GBP', '25%', '李薇(欧洲组)', 'FBA欧洲', '脱欧独立定价'],
        ['TikTok Shop US', 'USD', '35%', '王杰(直播组)', '美西仓+杭州调拨', '达人橱窗+自播并行'],
        ['TikTok Shop UK', 'GBP', '35%', '王杰(直播组)', 'FBA欧洲', '达人档期密集，券核销放大'],
        ['MercadoLibre MX', 'MXN', '10%', '赵敏(拉美组)', '墨西哥海外仓', '西语转化待验证'],
    ], [16, 7, 14, 18, 18, 30], '市场与运营分工', freeze=4)
    wb.save(os.path.join(ATT, '附件04_活动与市场信息.xlsx'))

    # ============ derived.json ============
    derived = dict(
        campaign=CAMPAIGN, window=DAYS, elapsed=ELAPSED, total_days=TOTAL_DAYS,
        report_date=REPORT_DATE, budgets=BUDGET, plan_pct=PLAN_PCT,
        results={m: {k: results[m][k] for k in
                     ['budget', 'cum_plan', 'cum_act', 'rate', 'prog', 'proj',
                      'proj_ratio', 'status', 'flags', 'remain']} for m in W.MARKETS},
        plan={m: plan_daily(m) for m in W.MARKETS},
        actual={m: ACTUAL[m] for m in W.MARKETS},
        sku_mkt={f'{m}|{s}': sku_mkt[(m, s)] for m in W.MARKETS for s in SKU_SCOPE},
        sku_scope=SKU_SCOPE, sku_weights=SKU_WEIGHTS,
        totals=dict(budget=total_budget,
                    cum_act=sum(results[m]['cum_act'] for m in W.MARKETS),
                    cum_plan=sum(results[m]['cum_plan'] for m in W.MARKETS)),
    )
    json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'),
              ensure_ascii=False, indent=1, default=str)
    for m in W.MARKETS:
        r = results[m]
        print(f"{m}: cum={r['cum_act']} plan={r['cum_plan']} rate={r['rate']*100:.1f}% "
              f"prog={r['prog']*100:.1f}% proj={r['proj']:.0f} ratio={r['proj_ratio']:.3f} "
              f"status={r['status']} flags={r['flags']} remain={r['remain']}")
    print('totals:', derived['totals'])


if __name__ == '__main__':
    main()
