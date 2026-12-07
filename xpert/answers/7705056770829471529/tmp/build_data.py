#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056770829471529 · 拉新与激活工作流/测算新客获取成本
场景：棉朵BloomBaby 增长团队，2025-11-01（双11启动日）。
Q4 拉新预算审批前，基于近60天（2025-09-01~10-31）分渠道投放与新客数据，
按 NC-01~08 口径测算各渠道 CAC、对照目标 CAC 上限，并按 B-01~05 规则
给出 Q4 预算分配建议。生成 attachments(5份) + deliverables + tmp/derived.json。
所有 golden 数字由本脚本实际计算。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave36_common import style_sheet, to_usd  # noqa: E402

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

EUR2USD = 1 / 0.91          # wave36_common FX：EUR→USD（1 EUR = $1.0989，2025-10锚点）
PERIOD = '2025-09-01~10-31（60天）'
Q4_DAYS = 61                # 2025-11-01~12-31

# ============ 附件02 原始数据：渠道 × 月 ============
# (渠道, 月份, 币种, 总花费, 品牌防御剔除花费(NC-05), 新客订单, 其中品牌防御归因, 新客GMV原币, 自然新客, 备注)
RAW = [
 ('Amazon US Sponsored Ads', '2025-09', 'USD', 95200.0, 12000.0, 1180, 210, 171100.0, 0, '含品牌防御campaign $12,000/210单，按NC-05剔除出拉出口径'),
 ('Amazon US Sponsored Ads', '2025-10', 'USD', 98600.0, 0.0,     1270, 0,   184300.0, 0, ''),
 ('Amazon DE Sponsored Ads', '2025-09', 'EUR', 26400.0, 0.0,      980, 0,    43500.0, 0, ''),
 ('Amazon DE Sponsored Ads', '2025-10', 'EUR', 27600.0, 0.0,     1020, 0,    45800.0, 0, ''),
 ('Google Ads（独立站）',     '2025-09', 'USD', 36100.0, 0.0,      265, 0,    38200.0, 0, ''),
 ('Google Ads（独立站）',     '2025-10', 'USD', 38100.0, 0.0,     255, 0,    36900.0, 0, '10-18~24落地页故障期无效消耗约$6,500，按NC-07仍计入成本并披露'),
 ('TikTok Ads US/UK',       '2025-09', 'USD', 29400.0, 0.0,      390, 0,    55400.0, 0, ''),
 ('TikTok Ads US/UK',       '2025-10', 'USD', 29500.0, 0.0,      390, 0,    55100.0, 0, ''),
 ('自然流量/品牌词（无付费归因）','2025-09','USD',0.0,0.0,        930, 0,    0.0,     930, '含品牌防御campaign重分类订单（见US 9月备注）'),
 ('自然流量/品牌词（无付费归因）','2025-10','USD',0.0,0.0,        960, 0,    0.0,     960, ''),
]
# 达人佣金单独一行（非按月拆分）
AFF_NEW_ORDERS = 2050
AFF_NEW_GMV = 287000.0
AFF_OLD_COMM = 4200.0     # 老客复购佣金，不计入(NC-08)
AFF_RATE = 0.15

# ============ LTV 参数（附件03） ============
AOV_FIRST = 150.0          # 新客首单AOV USD
AOV_REPEAT = 135.0         # 复购AOV USD
ORDERS_Y1 = 4.2            # 新客首年人均订单数（含首单）
MARGIN = 0.45              # 贡献毛利率（售价-货品-履约-平台佣金后）
LTV_TARGET = 3.0           # 目标 LTV:CAC
REPEAT_N = ORDERS_Y1 - 1   # 复购次数
LTV = (AOV_FIRST + REPEAT_N * AOV_REPEAT) * MARGIN
CAC_CAP = LTV / LTV_TARGET

# ============ Q4 预算规则（附件04） ============
Q4_BUDGET = 720000.0
OVER_KEEP = 0.60           # B-02 超标渠道保底系数（近60天月均×0.6 → 即60天花费×0.3）
CAP_MULT = 1.5             # B-03 单渠道上限 = 近60天花费×1.5（=月均×3）

# ============ 聚合计算 ============
def agg():
    ch = {}
    for name, month, ccy, spend, excl, orders, brand, gmv, organic, memo in RAW:
        d = ch.setdefault(name, dict(ccy=ccy, spend=0.0, excl=0.0, orders=0,
                                      brand=0, gmv=0.0, organic=0, gmv_paid=0.0))
        d['spend'] += spend; d['excl'] += excl; d['orders'] += orders
        d['brand'] += brand; d['gmv'] += gmv; d['organic'] += organic
        # 新客GMV剔除品牌防御归因部分（按订单数占比，NC-05）
        d['gmv_paid'] += gmv * (orders - brand) / orders if orders else 0.0
    # 拉新口径：spend - 品牌防御剔除花费；paid_orders = orders - 品牌防御归因
    for name, d in ch.items():
        rate = EUR2USD if d['ccy'] == 'EUR' else 1.0
        d['spend_usd'] = (d['spend'] - d['excl']) * rate
        d['gmv_usd'] = d['gmv_paid'] * rate
        d['paid_orders'] = d['orders'] - d['brand']
        d['cac'] = d['spend_usd'] / d['paid_orders'] if d['paid_orders'] else None
    # 达人佣金
    aff_spend = AFF_NEW_GMV * AFF_RATE
    aff = dict(name='TikTok Shop 达人带货佣金', ccy='USD', spend=aff_spend, excl=0.0,
               spend_usd=aff_spend, gmv_usd=AFF_NEW_GMV, paid_orders=AFF_NEW_ORDERS,
               cac=aff_spend / AFF_NEW_ORDERS, organic=0)
    return ch, aff

CH, AFF = agg()
PAID = {k: v for k, v in CH.items() if v['paid_orders'] > 0 and v['spend_usd'] > 0}
PAID['TikTok Shop 达人带货佣金'] = AFF
ORG = CH['自然流量/品牌词（无付费归因）']

paid_spend = sum(v['spend_usd'] for v in PAID.values())
paid_orders = sum(v['paid_orders'] for v in PAID.values())
blended = paid_spend / paid_orders
organic_total = ORG['organic'] + CH['Amazon US Sponsored Ads']['brand']  # NC-05重分类

def cac_verdict(cac):
    return '达标' if cac <= CAC_CAP else '超标'

for k, v in PAID.items():
    v['verdict'] = cac_verdict(v['cac'])
    v['ratio'] = v['cac'] / CAC_CAP

# ============ Q4 预算分配（B-01~05） ============
over = [k for k, v in PAID.items() if v['verdict'] == '超标' and k != 'TikTok Shop 达人带货佣金']
under = [k for k, v in PAID.items() if v['verdict'] == '达标' and k != 'TikTok Shop 达人带货佣金']
# B-02 超标渠道保底 = 60天花费USD×0.3（月均×0.6）
alloc = {}
for k in over:
    alloc[k] = PAID[k]['spend_usd'] * 0.30
reserved = sum(alloc.values())
remaining = Q4_BUDGET - reserved
# B-03 达标渠道按新客订单权重分配剩余预算
under_orders = sum(PAID[k]['paid_orders'] for k in under)
raw_alloc = {k: remaining * PAID[k]['paid_orders'] / under_orders for k in under}
# B-03 上限 = 60天花费USD×1.5
cap = {k: PAID[k]['spend_usd'] * CAP_MULT for k in under}
for k in under:
    alloc[k] = min(raw_alloc[k], cap[k])
alloc_total = sum(alloc.values()) + reserved * 0  # alloc already includes over
# 机动池 = Q4预算 - 已分配合计（含超标保底）
alloc_all = dict(alloc); alloc_all.update({k: alloc[k] for k in over})
alloc_sum = sum(alloc_all.values())
reserve_pool = Q4_BUDGET - alloc_sum
# 修正：alloc 已含 over+under，alloc_sum 即全部已分配
# 预期新客 = 预算/CAC
for k, b in alloc_all.items():
    PAID[k]['q4_budget'] = b
    PAID[k]['q4_new'] = b / PAID[k]['cac']
# 达人佣金不占预算，按日均外推 Q4
AFF_Q4_NEW = AFF_NEW_ORDERS / 60 * Q4_DAYS
ORG_Q4_NEW = organic_total / 60 * Q4_DAYS
q4_paid_new = sum(v['q4_new'] for v in PAID.values() if 'q4_budget' in v)
q4_total_new = q4_paid_new + AFF_Q4_NEW + ORG_Q4_NEW
# 第三轮口径切换：分配后混合CAC分母=付费归因新客合计，含达人日均外推（与附件04 KPI「Q4新增付费归因新客」口径一致）
q4_alloc_cac = sum(v['q4_budget'] for v in PAID.values() if 'q4_budget' in v) / (q4_paid_new + AFF_Q4_NEW)

summary = dict(
    period=PERIOD, ltv=round(LTV, 2), cac_cap=round(CAC_CAP, 2),
    paid_spend=round(paid_spend, 2), paid_orders=paid_orders, blended=round(blended, 2),
    organic_total=organic_total, q4_budget=Q4_BUDGET,
    alloc={k: round(v, 2) for k, v in alloc_all.items()}, reserve_pool=round(reserve_pool, 2),
    q4_new={k: round(v['q4_new']) for k, v in PAID.items() if 'q4_budget' in v},
    aff_q4_new=round(AFF_Q4_NEW), org_q4_new=round(ORG_Q4_NEW),
    q4_paid_new=round(q4_paid_new), q4_total_new=round(q4_total_new),
    q4_alloc_cac=round(q4_alloc_cac, 2),
)
json.dump(dict(ch={k: {kk: (round(vv, 4) if isinstance(vv, float) else vv) for kk, vv in v.items() if kk != 'months'} for k, v in PAID.items()},
               aff={k: v for k, v in AFF.items()}, org=ORG, summary=summary),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print(json.dumps(summary, ensure_ascii=False, indent=1))
for k, v in PAID.items():
    print(f"{k:28s} spend${v['spend_usd']:>10,.2f} orders{v['paid_orders']:>5d} CAC${v['cac']:>8.2f} "
          f"{v['verdict']}({v['ratio']*100:.1f}%) Q4预算${v.get('q4_budget',0):>10,.0f} 预期新客{v.get('q4_new',0):>8,.0f}")

# ============ 5. xlsx ============
import openpyxl

# ---------- 附件01 新客口径与归因规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '新客口径与归因规则'
hdr = ['规则编号', '规则名称', '规则内容', '适用范围']
rules = [
 ('NC-01', '新客定义', '新客=全渠道去重后的首单客户；同一客户在多个渠道的首单只计一次', '全部新客统计'),
 ('NC-02', '付费归因窗口', '用户点击广告后7天内完成首单，归因于该渠道（last-click）；无付费点击记录的首单计入自然新客', '付费渠道'),
 ('NC-03', 'Amazon归因口径', 'Amazon买家无邮箱无法跨店去重，按Sponsored Products广告活动归因近似；品牌词防御campaign不计拉新投放', 'Amazon US/DE'),
 ('NC-04', '自然新客口径', '无付费归因的首单计入自然新客（自然搜索/直接访问/品牌防御campaign归因单），不计获客成本', '全部渠道'),
 ('NC-05', '品牌防御剔除', '品牌词防御campaign的花费与归因订单不计入拉新CAC分子分母，归因订单重分类为自然新客', 'Amazon US'),
 ('NC-06', '币种折算', '统一折算USD：EUR按1.0989（EUR/CNY 7.80÷USD/CNY 7.10，2025-10均值锚点）、MXN按0.0577；不得使用当月浮动汇率', '全部非USD数据'),
 ('NC-07', '无效消耗口径', '落地页故障/作弊点击等无效消耗仍计入渠道获客成本（保守口径），但须在报告中单独披露金额与原因', '全部付费渠道'),
 ('NC-08', '达人佣金口径', '仅新客归因订单的佣金计入拉新成本；老客复购订单佣金不计入', 'TikTok Shop达人渠道'),
 ('NC-09', 'CAC计算口径', '渠道CAC=该渠道拉新获客成本÷该渠道拉新新客订单数；混合CAC=全部付费获客成本÷全部付费归因新客', 'CAC测算'),
 ('NC-10', '统计窗口', '历史测算窗口=2025-09-01~10-31共60天；Q4测算窗口=2025-11-01~12-31共61天', '测算口径'),
]
style_sheet(ws, hdr, rules, [9, 16, 88, 14],
            '棉朵BloomBaby · Q4拉新预算审批项目 · 附件01 新客口径与归因规则（NC-01~NC-10，唯一判定依据）',
            notes=['说明：以上规则为新客定义、归因、币种与成本口径的唯一判定依据；未定义口径不得自行假设。'])
wb.save(os.path.join(ATT, '附件01_新客口径与归因规则.xlsx'))

# ---------- 附件02 渠道投放与新客数据 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道投放数据'
hdr = ['渠道', '月份', '币种', '总花费(原币)', '其中品牌防御花费(原币)', '新客订单数', '其中品牌防御归因订单',
       '新客GMV(原币)', '自然新客数', '备注']
data = [[n, m, c, s, e, o, b, g, og, memo] for n, m, c, s, e, o, b, g, og, memo in RAW]
style_sheet(ws, hdr, data, [26, 10, 6, 15, 18, 11, 18, 14, 11, 52],
            '棉朵BloomBaby · 附件02 渠道投放与新客数据（2025-09-01~10-31，60天）',
            notes=['口径说明：①新客订单数=该渠道归因新客首单订单数（NC-02）；②品牌防御花费与归因订单按NC-05从拉入口径剔除；'
                   '③自然新客行为无付费归因首单（NC-04），不含品牌防御重分类订单（该部分计入自然新客合计但不在本行）；'
                   '④Google 10月备注所述无效消耗按NC-07仍计入成本；⑤达人佣金不按月拆分，见下方汇总行。'])
# 汇总区
r = ws.max_row + 2
ws.cell(r, 1, 'TikTok Shop 达人带货佣金（60天合计）').font = openpyxl.styles.Font(bold=True)
ws.cell(r + 1, 1, '新客归因订单数'); ws.cell(r + 1, 3, AFF_NEW_ORDERS)
ws.cell(r + 2, 1, '新客归因GMV(USD)'); ws.cell(r + 2, 3, AFF_NEW_GMV)
ws.cell(r + 3, 1, '佣金率'); ws.cell(r + 3, 3, '15%')
ws.cell(r + 4, 1, '新客归因佣金成本(USD)'); ws.cell(r + 4, 3, round(AFF_NEW_GMV * AFF_RATE, 2))
ws.cell(r + 5, 1, '老客复购佣金(USD，不计入拉新成本)'); ws.cell(r + 5, 3, AFF_OLD_COMM)
wb.save(os.path.join(ATT, '附件02_渠道投放与新客数据.xlsx'))

# ---------- 附件03 新客质量与LTV参数 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'LTV参数'
hdr = ['参数', '数值', '口径说明']
rows = [
 ('新客首单AOV(USD)', AOV_FIRST, '近12个月新客首单客单价均值'),
 ('复购AOV(USD)', AOV_REPEAT, '新客首年复购订单客单价均值'),
 ('新客首年人均订单数', ORDERS_Y1, '含首单；复购次数=4.2-1=3.2次'),
 ('贡献毛利率', MARGIN, '售价-货品成本-履约费-平台佣金后的贡献毛利/售价'),
 ('12个月LTV(贡献毛利USD)', round(LTV, 2), '(首单AOV+复购次数×复购AOV)×贡献毛利率'),
 ('目标LTV:CAC', LTV_TARGET, '公司Q4增长红线：LTV贡献毛利为CAC的3倍'),
 ('目标CAC上限(USD)', round(CAC_CAP, 2), 'LTV÷目标LTV:CAC=261.90÷3.0'),
 ('新客退款率(12个月)', '18.5%', '新客首年订单退款率，已含在贡献毛利率口径内不再调整'),
]
style_sheet(ws, hdr, rows, [26, 14, 66],
            '棉朵BloomBaby · 附件03 新客质量与LTV参数（2025-11-01基线）',
            notes=['说明：LTV按新客首年（首单+复购）贡献毛利口径；目标CAC上限=12个月LTV÷目标LTV:CAC比。'])
ws2 = wb.create_sheet('汇率与币种')
hdr2 = ['币种', '折算USD汇率', '依据']
rows2 = [('USD', 1.0, '基准'), ('EUR', round(EUR2USD, 4), 'EUR/CNY 7.80÷USD/CNY 7.10（2025-10均值锚点）'),
         ('GBP', round(1 / 1.27, 4), 'USD/GBP 1.27（2025-10均值锚点）'), ('MXN', round(0.41 / 7.10, 4), 'MXN/CNY 0.41÷USD/CNY 7.10'),
         ('CNY', round(1 / 7.10, 4), 'USD/CNY 7.10')]
style_sheet(ws2, hdr2, rows2, [8, 16, 60], '棉朵BloomBaby · 汇率锚点（2025-10均值）', notes=None)
wb.save(os.path.join(ATT, '附件03_新客质量与LTV参数.xlsx'))

# ---------- 附件04 Q4预算与分配规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '预算与分配规则'
hdr = ['规则编号', '规则名称', '规则内容', '数值/参数']
rules = [
 ('B-01', 'Q4广告预算总额', 'Q4（2025-11-01~12-31）拉新广告预算合计$720,000；不含达人佣金（变动成本）与自然流量', '$720,000'),
 ('B-02', '超标渠道保底', 'CAC>目标CAC上限的付费渠道，Q4预算=近60天月均花费×60%（保留基本盘、降本增效）', '月均×0.6'),
 ('B-03', '达标渠道分配', 'CAC≤上限的付费渠道分配剩余预算，按各渠道近60天拉新新客订单数占比分配；单渠道Q4预算上限=近60天花费×1.5（=月均×3），超出部分计入机动池', '权重=新客订单占比；上限=60天花费×1.5'),
 ('B-04', '达人佣金处理', 'TikTok Shop达人佣金按15%×新客GMV计提，不占用广告预算，单独列示', '佣金率15%'),
 ('B-05', '机动池', 'B-03分配后剩余预算计入机动池，用于Q4中期按实际边际CAC释放，本次测算不分配', '—'),
 ('B-06', '自然新客', '自然新客不计获客成本、不参与预算分配，仅作Q4新客总量参考', '—'),
]
style_sheet(ws, hdr, rules, [9, 16, 84, 30],
            '棉朵BloomBaby · 附件04 Q4预算与分配规则（B-01~B-06，唯一判定依据）',
            notes=['说明：以上规则为Q4预算分配的唯一判定依据；渠道CAC以附件01~03口径复算为准。'])
ws2 = wb.create_sheet('Q4目标与KPI')
hdr2 = ['指标', '目标值', '口径说明']
kpi = [
 ('Q4新增付费归因新客', '≥7,500人', 'Σ各付费渠道Q4预算÷渠道CAC测算值+达人渠道日均外推'),
 ('Q4新增新客合计', '≥11,000人', '付费归因+达人+自然新客合计'),
 ('Q4分配后混合CAC', '≤$87.30', '已分配预算合计÷付费归因新客合计（不含机动池）'),
 ('超标渠道数量', '≤1个', 'CAC>上限且非达人佣金渠道'),
 ('机动池规模', '如实披露', 'B-03上限约束产生的未分配预算'),
]
style_sheet(ws2, hdr2, kpi, [22, 16, 70], '棉朵BloomBaby · Q4拉新目标与KPI', notes=None)
wb.save(os.path.join(ATT, '附件04_Q4预算与分配规则.xlsx'))

# ---------- 附件05 投放异常与口径备注 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '异常与备注'
hdr = ['编号', '事项', '涉及渠道/月份', '金额/数量', '处理口径', '规则依据']
rows = [
 ('EX-01', '品牌词防御campaign投放', 'Amazon US · 2025-09', '花费$12,000；归因新客210单', '花费与订单均从拉入口径剔除，订单重分类为自然新客', 'NC-03/NC-05'),
 ('EX-02', '独立站落地页故障', 'Google Ads · 2025-10-18~24', '无效消耗约$6,500', '仍计入Google获客成本，并在报告中单独披露', 'NC-07'),
 ('EX-03', '达人佣金含老客订单', 'TikTok Shop达人 · 60天', '老客复购佣金$4,200', '不计入新客获取成本，仅新客归因佣金$43,050计入', 'NC-08'),
 ('EX-04', 'Amazon DE币种', 'Amazon DE · 全周期', '花费€54,000；GMV€89,300', '按NC-06锚点汇率折USD（1 EUR=$1.0989），不用当月浮动汇率', 'NC-06'),
 ('EX-05', '自然新客口径', '全部渠道', '60天自然新客1,890单+品牌防御重分类210单=2,100单', '自然新客不计成本、不参与CAC分母', 'NC-04/NC-05'),
 ('EX-06', '统计窗口', '全部', '历史60天（09-01~10-31）；Q4共61天（11-01~12-31）', 'Q4外推按日均×61天', 'NC-10'),
]
style_sheet(ws, hdr, rows, [8, 22, 24, 34, 52, 14],
            '棉朵BloomBaby · 附件05 投放异常与口径备注（EX-01~EX-06）',
            notes=['说明：本表为投放数据的异常事项与口径裁定记录，处理口径以附件01规则为准。'])
wb.save(os.path.join(ATT, '附件05_投放异常与口径备注.xlsx'))

# ---------- 交付物 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '渠道CAC测算'
hdr = ['渠道', '获客成本(USD)', '拉新新客订单', 'CAC(USD)', '目标CAC上限', '达标判定', '达标率%',
       '2025-09 CAC', '2025-10 CAC', 'Q4预算(USD)', 'Q4预期新客', '备注']
def m_cac(name, month_filter):
    # 月度CAC：仅广告渠道有月度拆分；达人佣金无月度拆分
    spend = orders = 0.0
    for n, m, c, s, e, o, b, g, og, memo in RAW:
        if n == name and m == month_filter:
            rate = EUR2USD if c == 'EUR' else 1.0
            spend += (s - e) * rate
            orders += (o - b)
    return spend / orders if orders else None
rows = []
for k, v in PAID.items():
    if k == 'TikTok Shop 达人带货佣金':
        m9 = m10 = None
    else:
        m9 = m_cac(k, '2025-09'); m10 = m_cac(k, '2025-10')
    note = '达人佣金渠道，不占广告预算（B-04）' if k == 'TikTok Shop 达人带货佣金' else \
           ('超标渠道，Q4保底=月均×0.6（B-02）' if v['verdict'] == '超标' else '达标渠道，按权重分配（B-03）')
    rows.append([k, round(v['spend_usd'], 2), v['paid_orders'], round(v['cac'], 2), round(CAC_CAP, 2),
                 v['verdict'], round(v['ratio'] * 100, 1),
                 round(m9, 2) if m9 else '—', round(m10, 2) if m10 else '—',
                 round(v.get('q4_budget', 0), 2) if 'q4_budget' in v else '—',
                 round(v.get('q4_new', 0)) if 'q4_new' in v else '—', note])
# 汇总行
rows.append(['合计（付费渠道）', round(paid_spend, 2), paid_orders, round(blended, 2), round(CAC_CAP, 2),
             '达标' if blended <= CAC_CAP else '超标', round(blended / CAC_CAP * 100, 1), '—', '—',
             round(sum(v.get('q4_budget', 0) for v in PAID.values()), 2),
             round(q4_paid_new), '混合CAC=付费成本÷付费新客（NC-09）'])
style_sheet(ws, hdr, rows, [26, 14, 12, 10, 12, 9, 9, 11, 11, 13, 11, 40],
            '棉朵BloomBaby · Q4新客获取成本测算表（历史窗口2025-09-01~10-31）',
            notes=['口径：CAC=拉新获客成本÷拉新新客订单（NC-09）；品牌防御剔除（NC-05）、无效消耗保留（NC-07）、'
                   '达人佣金仅新客部分（NC-08）、EUR按1.0989折USD（NC-06）。'])

ws2 = wb.create_sheet('LTV与目标CAC')
hdr2 = ['项目', '数值', '计算过程']
rows2 = [
 ('新客首单AOV(USD)', AOV_FIRST, '附件03基线'),
 ('复购次数(首年)', REPEAT_N, '人均订单4.2-首单1=3.2次'),
 ('复购AOV(USD)', AOV_REPEAT, '附件03基线'),
 ('首年收入(USD)', round(AOV_FIRST + REPEAT_N * AOV_REPEAT, 2), '150+3.2×135=582'),
 ('贡献毛利率', MARGIN, '附件03基线'),
 ('12个月LTV贡献毛利(USD)', round(LTV, 2), '582×45%'),
 ('目标LTV:CAC', LTV_TARGET, '增长红线'),
 ('目标CAC上限(USD)', round(CAC_CAP, 2), '261.90÷3.0=87.30'),
 ('混合CAC(USD)', round(blended, 2), f'{paid_spend:,.2f}÷{paid_orders:,}={blended:.2f}'),
 ('混合CAC达标率', f'{blended / CAC_CAP * 100:.1f}%', '混合CAC÷上限'),
]
style_sheet(ws2, hdr2, rows2, [26, 14, 50], '棉朵BloomBaby · LTV与目标CAC测算', notes=None)

ws3 = wb.create_sheet('Q4预算分配')
hdr3 = ['渠道', 'Q4预算(USD)', '分配规则', '预期新客', '预期CAC', '说明']
rows3 = []
for k in ['Amazon US Sponsored Ads', 'Amazon DE Sponsored Ads', 'TikTok Ads US/UK', 'Google Ads（独立站）']:
    v = PAID[k]
    rule = 'B-02超标保底' if v['verdict'] == '超标' else ('B-03达标分配' if k != 'TikTok Ads US/UK' else 'B-03达标分配(触上限)')
    rows3.append([k, round(v.get('q4_budget', 0), 2), rule, round(v.get('q4_new', 0)),
                  round(v['q4_budget'] / v['q4_new'], 2) if v.get('q4_new') else v['cac'],
                  '单渠道上限=60天花费×1.5' if abs(v.get('q4_budget', 0) - v['spend_usd'] * 1.5) < 1 else '按新客订单权重分配'])
rows3.append(['TikTok Shop 达人佣金', '不占预算', 'B-04按15%×新客GMV计提', round(AFF_Q4_NEW),
              round(AFF['cac'], 2), '按近60天日均×61天外推'])
rows3.append(['自然流量/品牌词', '不占预算', 'B-06不计成本', round(ORG_Q4_NEW), '—', '按近60天日均×61天外推'])
rows3.append(['机动池', round(reserve_pool, 2), 'B-05未分配', '—', '—', 'Q4中期按边际CAC释放'])
rows3.append(['Q4预算合计', round(Q4_BUDGET, 2), 'B-01', '—', '—', '广告预算$720,000'])
rows3.append(['Q4预期新客合计', '—', '—', round(q4_total_new), '—',
              f"付费{round(q4_paid_new):,}+达人{round(AFF_Q4_NEW):,}+自然{round(ORG_Q4_NEW):,}"])
style_sheet(ws3, hdr3, rows3, [26, 14, 22, 11, 11, 44],
            '棉朵BloomBaby · Q4预算分配建议（B-01~B-06口径）',
            notes=['口径：预期新客=Q4预算÷渠道历史CAC；达人/自然渠道按日均外推；机动池=预算-已分配合计。'])

ws4 = wb.create_sheet('异常与结论')
rows4 = [
 ['EX-01 品牌防御剔除', 'Amazon US 9月品牌防御花费$12,000与归因订单210单已从拉入口径剔除（NC-05），US渠道CAC按拉新口径$81.16计算'],
 ['EX-02 无效消耗披露', 'Google 10月落地页故障无效消耗约$6,500仍计入成本（NC-07），Google CAC=$142.69为全渠道最高，超标163.4%'],
 ['EX-03 达人佣金口径', '仅新客归因佣金$43,050计入（NC-08），老客佣金$4,200剔除；达人CAC=$21.00为全渠道最低'],
 ['EX-04 汇率口径', 'EUR按锚点1.0989折USD（NC-06），Amazon DE 60天花费€54,000=$59,341'],
 ['结论-渠道判定', f"目标CAC上限${CAC_CAP:.2f}：达标渠道=Amazon US(${PAID['Amazon US Sponsored Ads']['cac']:.2f})/Amazon DE(${PAID['Amazon DE Sponsored Ads']['cac']:.2f})/TikTok Ads(${PAID['TikTok Ads US/UK']['cac']:.2f})/达人(${AFF['cac']:.2f})；超标=Google(${PAID['Google Ads（独立站）']['cac']:.2f})"],
 ['结论-预算分配', f"Q4预算$720,000：Google保底${alloc_all['Google Ads（独立站）']:,.0f}；US/DE/TikTok按权重分配但均触3倍增幅上限（${alloc_all['Amazon US Sponsored Ads']:,.0f}/${alloc_all['Amazon DE Sponsored Ads']:,.0f}/${alloc_all['TikTok Ads US/UK']:,.0f}）；机动池${reserve_pool:,.0f}待Q4中期释放"],
 ['结论-Q4预期', f"Q4预期新客约{round(q4_total_new):,}人（付费{round(q4_paid_new):,}+达人{round(AFF_Q4_NEW):,}+自然{round(ORG_Q4_NEW):,}）；分配后混合CAC${q4_alloc_cac:.2f}=已分配预算${sum(v['q4_budget'] for v in PAID.values() if 'q4_budget' in v):,.0f}÷付费归因新客{round(q4_paid_new + AFF_Q4_NEW):,}（付费{round(q4_paid_new):,}+达人{round(AFF_Q4_NEW):,}）≤上限${CAC_CAP:.2f}，达标"],
 ['建议', '①Google Ads Q4仅保留保底预算并整改落地页后再评估扩量；②机动池优先释放给Amazon DE（CAC最低$29.67且欧洲站放量期）；③达人佣金渠道维持15%佣金率、扩充达人名录；④US/TikTok已触增幅上限，Q4中期按边际CAC数据决定是否追加'],
]
style_sheet(ws4, ['项目', '内容'], rows4, [22, 120],
            '棉朵BloomBaby · 异常处理与测算结论', notes=None)
wb.save(os.path.join(DEL, 'Q4新客获取成本测算与预算分配建议.xlsx'))
print('XLSX DONE')
