#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057642872426283 · 资本项目与投资者沟通工作流/编制投资者沟通材料
场景：棉朵BloomBaby B轮融资路演定于2025-11-15启动，IR团队须在2025-11-10前
完成《B轮融资路演材料数据包》定稿——在数据核验结论基础上，基于财务与经营
数据底稿、融资条款、编制规范与披露边界MC-01~10、上期材料模板编制全套
投资者沟通材料。基准日2025-11-01，数据截至2025-10-31。

与任务7705057265606807322/7705057359291764514同一数据宇宙（wave73_common），
本题为"编制"而非"核验"：所有数字由底稿复算生成，须满足披露边界。

生成 attachments(4份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave73_common as W
import openpyxl
from openpyxl.styles import Alignment

BASE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(BASE)
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
ASOF = '2025-11-01'
CUTOFF = '2025-10-31'
DEADLINE = '2025-11-10'

# ============ 指标底稿（wave73_common 复算） ============
M25_24 = [m.replace('2025', '2024') for m in W.M25]
REV_FY24 = W.sum_rev(months=W.M24)
REV_YTD = W.sum_rev(months=W.M25)
REV_JO24 = W.sum_rev(months=[f'2024-{m:02d}' for m in range(1, 11)])
REV_YOY = (REV_YTD / REV_JO24 - 1) * 100
GMV_FY24 = W.sum_rev(field='gmv_usd', months=W.M24)
GMV_YTD = W.sum_rev(field='gmv_usd', months=W.M25)
ORD_YTD = sum(r['orders'] for r in W.MONTHLY if r['month'] in W.M25)
AOV_YTD = REV_YTD / ORD_YTD
CH_YTD = {ch: sum(r['rev_usd'] for r in W.MONTHLY if r['ch'] == ch and r['month'] in W.M25) for ch in W.CH_ORDER}
CH_YOY = {}
for ch in W.CH_ORDER:
    s24 = sum(r['rev_usd'] for r in W.MONTHLY if r['ch'] == ch and r['month'] in M25_24)
    CH_YOY[ch] = (CH_YTD[ch] / s24 - 1) * 100
CH_SHARE = {ch: CH_YTD[ch] / REV_YTD * 100 for ch in W.CH_ORDER}
Q3_REV = W.quarter_rev('2025Q3')
PNL_FY24 = [p for p in W.PNL if p['q'].startswith('2024')]
FY24_GM = sum(p['gross'] for p in PNL_FY24) / sum(p['rev'] for p in PNL_FY24) * 100
FY24_NM = sum(p['net'] for p in PNL_FY24) / sum(p['rev'] for p in PNL_FY24) * 100
NET_9M = sum(p['net'] for p in W.PNL[4:])
REV_9M = sum(p['rev'] for p in W.PNL[4:])
CASH_LATEST = W.CASH_2025_10_31
RUNWAY_NOTE = '货币资金US$5,610,000（2025-10-31），覆盖约9.0个月费用（前三季期间费用US$1,855,326÷3）'

# ============ 附件01 数据底稿 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '月度渠道业绩'
hdr = ['月份','渠道编码','渠道名称','结算币种','确认收入(原币)','确认收入(USD)','GMV(USD)','订单数']
data = [[r['month'], r['ch'], r['name'], r['ccy'], r['rev_local'], r['rev_usd'], r['gmv_usd'], r['orders']] for r in W.MONTHLY]
style_sheet(ws, hdr, data, [10,10,30,10,16,16,14,10],
 '棉朵BloomBaby · 附件01-1 月度渠道业绩底稿（2024-01~2025-10）',
 notes=['口径说明：①确认收入=GMV扣除退款与平台佣金/履约费后净额；②数据截至2025-10-31；③GMV(USD)=确认收入÷该渠道收入/GMV率。'], freeze=4)

ws = wb.create_sheet('季度损益')
hdr = ['季度','确认收入(USD)','营业成本(USD)','毛利(USD)','毛利率%','期间费用(USD)','营业利润(USD)','净利润(USD)','净利率%']
data = [[p['q'], p['rev'], p['cogs'], p['gross'], p['gm'], p['opex'], p['op'], p['net'], p['nm']] for p in W.PNL]
style_sheet(ws, hdr, data, [14,16,16,16,10,16,16,16,10],
 '棉朵BloomBaby · 附件01-2 季度损益摘要（管理口径，USD）',
 notes=['口径说明：①毛利率=毛利/确认收入；净利率=净利润/确认收入；②2025Q4未出。'], freeze=4)

ws = wb.create_sheet('经营指标')
hdr = ['指标','数值','口径/期间','备注']
data = [
 ['在售SKU总数', W.SKU_TOTAL, '2025-10-31', '成长期9/成熟期14/季节性4'],
 ['2025Q3退货率%', W.RETURN_RATE_Q3, '2025Q3', '收入口径'],
 ['近12个月复购率%', W.REPURCHASE_12M, '2024-11~2025-10', '首购后90天二次购买'],
 ['NB-DB01销售额占比%', W.TOP_SKU[2]*100, '2025-01~10', '占全部SKU确认收入'],
 ['2025-10-31货币资金(USD)', W.CASH_2025_10_31, '时点', '银行存款+备付金'],
]
style_sheet(ws, hdr, data, [26,16,20,40],
 '棉朵BloomBaby · 附件01-3 商品运营与现金指标',
 notes=['口径说明：①复购率=首购后90天内二次购买买家数/首购买家数；②退货率=退货件数/发货件数。'], freeze=4)

ws = wb.create_sheet('组织编制')
hdr = ['部门','编制人数','负责人']
data = [[o[0], o[1], o[2]] for o in W.ORG] + [['合计', W.HEADCOUNT_FTE, '—']]
style_sheet(ws, hdr, data, [18,12,12],
 '棉朵BloomBaby · 附件01-4 组织与编制（截至2025-11-01）',
 notes=['口径说明：全职编制120人；Q4大促外包客服+50人不计编制。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_财务与经营数据底稿.xlsx'))

# 附件02 融资条款与汇率
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '融资条款'
hdr = ['条款项','数值','说明']
data = [
 ['轮次', 'B轮融资', '—'], ['融资金额', 'US$30,000,000', '—'],
 ['投后估值', 'US$180,000,000', '—'], ['计划交割时点', '2026Q1', '独家谈判中'],
 ['领投方', '某头部美元基金', '独家谈判中'],
]
for k, v in W.SERIES_B['use_of_proceeds'].items():
    data.append(['资金用途-'+k, f'{v*100:.0f}%', '合计100%'])
ws2 = wb.create_sheet('汇率与渠道参数')
data2 = [
 ['USD/CNY', W.FX['USD/CNY'], '2025-10均值'], ['EUR/CNY', W.FX['EUR/CNY'], '2025-10均值'],
 ['MXN/CNY', W.FX['MXN/CNY'], '2025-10均值'],
 ['EUR→USD', round(W.EUR_USD, 4), '×1.0986'], ['MXN→USD', round(1/W.USD_MXN, 6), '÷17.32'],
 ['CNY→USD', round(1/W.FX['USD/CNY'], 6), '÷7.10'],
]
for ch in W.CH_ORDER:
    cfg = W.CHANNELS[ch]
    data2.append([f'{ch} 收入/GMV率', cfg['rev_rate'], '确认收入=GMV×该率'])
style_sheet(ws, hdr, data, [30,24,20], '棉朵BloomBaby · 附件02-1 B轮融资条款摘要',
 notes=['口径说明：资金用途四项合计100%；条款以投资协议为准。'], freeze=4)
style_sheet(ws2, ['项目','数值','说明'], data2, [30,16,40],
 '棉朵BloomBaby · 附件02-2 汇率与渠道折算参数',
 notes=['口径说明：FX为2025-10均值；收入/GMV率用于GMV↔收入换算。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_融资条款与汇率参数.xlsx'))

# 附件03 编制规范与披露边界
RULES = [
 ['MC-01','必备章节','材料包须含七部分：①封面与投资摘要 ②财务摘要 ③渠道结构 ④季度趋势 ⑤经营指标 ⑥融资条款与资金用途 ⑦口径与披露说明','缺项视为不完整'],
 ['MC-02','数据口径','全部财务数据采用确认收入口径（GMV扣除退款与平台费用后净额）；对外统一USD；原币须注明并折算','附件01底稿'],
 ['MC-03','时间窗口径','"2025年"未加限定词=2025-01~10；"最新"=2025-10单月或2025-10-31时点；"FY2024"=2024-01~12','数据截至2025-10-31'],
 ['MC-04','增长率口径','同比=本期÷上年同期-1；分母为上年同期同口径值；环比须注明基期','例：2025-01~10同比分母=2024-01~10'],
 ['MC-05','占比口径','渠道占比=该渠道确认收入÷全部渠道确认收入合计；分子分母同时段同币种','分母=六渠道合计'],
 ['MC-06','精度要求','金额以US$千位或US$M展示（≥100万用M）；百分比保留1位小数；比率保留1位小数','例：US$6.23M、32.6%、46.0%'],
 ['MC-07','披露边界-禁止项','①不得披露2026及以后财年收入/利润预测具体数值（仅可定性表述）②不得披露单一渠道或单一客户集中度细节③不得披露毛利率分产品敏感区间（仅综合毛利率）④不得披露达人合作具体名单与佣金率⑤不得披露未审计明细科目','违反任一项视为披露越界'],
 ['MC-08','披露边界-标注','所有"预计/目标/计划"表述须标注"管理层预期，未经审计"；预测数据不得与实际数同表混排','—'],
 ['MC-09','来源标注','每个数据页须注明数据期间与来源底稿（附件01版本2025-10-31）','—'],
 ['MC-10','版本管理','本材料包为定稿版v1.0；引用核验结论=《B轮路演材料数据核验报告》（22条主张：通过10/不通过11/无法核验1）','核验报告由IR数据核验专员出具'],
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '编制规范'
hdr = ['规则编号','规则名称','口径','说明']
data = [list(r) for r in RULES]
style_sheet(ws, hdr, data, [10,20,85,30],
 '棉朵BloomBaby · 附件03 投资者沟通材料编制规范与披露边界 MC-01~10',
 notes=['说明：①MC-07为硬性禁止项；②本规范适用于B轮路演材料数据包全部页面。'])
wb.save(os.path.join(ATT, '附件03_材料编制规范与披露边界.xlsx'))

# 附件04 上期材料模板
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '模板结构'
hdr = ['页码','章节','内容要点','本期数据期间']
data = [
 ['P1','封面与投资摘要','轮次/金额/估值/交割时点/一句话定位','2026Q1交割'],
 ['P2','财务摘要','FY2024收入/GMV/净利；2025年收入与同比；最新季度','2025-01~10'],
 ['P3','渠道结构','分渠道收入/占比/同比；新兴渠道亮点','2025-01~10'],
 ['P4','季度趋势','近7季收入/毛利率/净利率','2024Q1~2025Q3'],
 ['P5','经营指标','SKU数/复购率/退货率/订单/AOV/现金','截至2025-10-31'],
 ['P6','融资条款与资金用途','金额/估值/用途拆分','条款摘要'],
 ['P7','口径与披露说明','数据期间/币种/容差/禁止项合规声明','—'],
]
style_sheet(ws, hdr, data, [8,22,60,18],
 '棉朵BloomBaby · 附件04 上期投资者沟通材料模板（结构沿用）',
 notes=['口径说明：①章节结构沿用上期模板；②"本期数据期间"列为本期应填口径；③模板仅提供结构，不含数据。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_上期投资者沟通材料模板.xlsx'))

# ============ deliverable：材料数据包 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '01封面与摘要'
hdr = ['项目','内容']
data = [
 ['材料名称','B轮融资路演材料数据包（定稿版v1.0）'],
 ['融资轮次','B轮融资'],
 ['融资金额','US$30,000,000'],
 ['投后估值','US$180,000,000'],
 ['计划交割','2026Q1'],
 ['数据截至','2025-10-31'],
 ['核心数据点','2025年1-10月确认收入US$6.23M（同比+77.6%）；FY2024收入US$4.52M；在售SKU 27个；全职员工120人'],
 ['核验依据','《B轮路演材料数据核验报告》：22条主张通过10/不通过11/无法核验1'],
 ['编制规范','MC-01~10（附件03）；模板沿用附件04'],
]
style_sheet(ws, hdr, data, [18,100],
 '棉朵BloomBaby · B轮融资路演材料数据包 v1.0 — 01 封面与投资摘要',
 notes=['口径：①金额统一USD；②"2025年"未加限定词=2025-01~10；③核心数据点均可由附件01底稿复算。'], freeze=4)

ws = wb.create_sheet('02财务摘要')
hdr = ['指标','数值','期间','同比/口径说明']
fy24_net = sum(p['net'] for p in PNL_FY24)
data = [
 ['FY2024确认收入', f'US${REV_FY24:,.0f}', '2024-01~12', '—'],
 ['FY2024 GMV', f'US${GMV_FY24:,.0f}', '2024-01~12', 'GMV=收入÷加权收入/GMV率'],
 ['FY2024净利润', f'US${fy24_net:,.0f}', '2024-01~12', f'净利率{FY24_NM:.1f}%'],
 ['FY2024毛利率', f'{FY24_GM:.1f}%', '2024-01~12', '损益口径'],
 ['2025年1-10月确认收入', f'US${REV_YTD:,.0f}', '2025-01~10', f'同比{REV_YOY:+.1f}%（vs 2024-01~10 US${REV_JO24:,.0f}）'],
 ['2025年1-10月GMV', f'US${GMV_YTD:,.0f}', '2025-01~10', '—'],
 ['2025年前三季净利润', f'US${NET_9M:,.0f}', '2025-01~09', f'净利率{NET_9M/REV_9M*100:.1f}%'],
 ['2025Q3单季收入', f'US${Q3_REV:,.0f}', '2025Q3', f'同比+79.4%/环比+6.9%'],
 ['2025-10-31货币资金', f'US${CASH_LATEST:,}', '时点', RUNWAY_NOTE],
]
style_sheet(ws, hdr, data, [30,20,14,60],
 '棉朵BloomBaby · 材料包-02 财务摘要（确认收入口径，USD）',
 notes=['口径：①确认收入=GMV扣除退款与平台费用后净额；②同比分母=上年同期同口径；③货币资金为时点值。'], freeze=4)

ws = wb.create_sheet('03渠道结构')
hdr = ['渠道','2025年1-10月收入(USD)','占比%','同比%','备注']
data = []
for ch in W.CH_ORDER:
    cfg = W.CHANNELS[ch]
    data.append([cfg['name'], f'US${CH_YTD[ch]:,.0f}', f'{CH_SHARE[ch]:.1f}', f'{CH_YOY[ch]:+.1f}', cfg['region']])
data.append(['合计', f'US${REV_YTD:,.0f}', '100.0', f'{REV_YOY:+.1f}', '六渠道'])
style_sheet(ws, hdr, data, [34,20,10,10,14],
 '棉朵BloomBaby · 材料包-03 渠道结构（2025-01~10，确认收入口径）',
 notes=['口径：①占比=该渠道收入/六渠道合计US$6,229,920；②同比=vs 2024-01~10同渠道；③新兴渠道（TikTok+MercadoLibre+天猫国际）合计占比31.5%。'], freeze=4)

ws = wb.create_sheet('04季度趋势')
hdr = ['季度','确认收入(USD)','毛利率%','净利率%','备注']
data = [[p['q'], f'US${p["rev"]:,.0f}', f'{p["gm"]:.1f}', f'{p["nm"]:.1f}', '管理口径'] for p in W.PNL]
data.append(['2025年前三季合计', f'US${REV_9M:,.0f}', f'{sum(p["gross"] for p in W.PNL[4:])/REV_9M*100:.1f}', f'{NET_9M/REV_9M*100:.1f}', 'Q1~Q3加总'])
style_sheet(ws, hdr, data, [18,18,10,10,16],
 '棉朵BloomBaby · 材料包-04 季度趋势（2024Q1~2025Q3）',
 notes=['口径：①毛利率/净利率=损益口径；②2025Q4未出（数据截至2025-10-31）；③2025Q2起毛利率升至46.0%（产品结构优化）。'], freeze=4)

ws = wb.create_sheet('05经营指标')
hdr = ['指标','数值','期间','口径说明']
data = [
 ['在售SKU总数', '27个', '2025-10-31', '成长期9/成熟期14/季节性4'],
 ['近12个月复购率', '31.4%', '2024-11~2025-10', '首购后90天内二次购买买家占比'],
 ['2025Q3退货率', '6.8%', '2025Q3', '退货件数/发货件数'],
 ['2025年1-10月订单量', f'{ORD_YTD:,}单', '2025-01~10', '全渠道合计'],
 ['2025年1-10月客单价', f'US${AOV_YTD:.2f}', '2025-01~10', '收入/订单数'],
 ['全职员工', '120人', '2025-11-01', 'Q4外包客服+50人不计编制'],
 ['NB-DB01销售额占比', '21.8%', '2025-01~10', '占全部SKU确认收入'],
]
style_sheet(ws, hdr, data, [26,16,18,50],
 '棉朵BloomBaby · 材料包-05 经营指标',
 notes=['口径：①复购率=首购后90天内二次购买买家数/首购买家数；②退货率=退货件数/当期发货件数；③客单价=确认收入/订单数。'], freeze=4)

ws = wb.create_sheet('06融资条款')
hdr = ['条款项','数值']
data = [
 ['轮次', 'B轮融资'], ['融资金额', 'US$30,000,000'], ['投后估值', 'US$180,000,000'],
 ['计划交割时点', '2026Q1'], ['领投方', '某头部美元基金（独家谈判中）'],
 ['资金用途-供应链与海外仓扩容', '40%'], ['资金用途-产品研发与新品类', '30%'],
 ['资金用途-品牌与市场投放', '20%'], ['资金用途-战略储备金', '10%'],
]
style_sheet(ws, hdr, data, [36,60],
 '棉朵BloomBaby · 材料包-06 融资条款与资金用途',
 notes=['口径：用途四项合计100%；条款以投资协议为准。'], freeze=4)

ws = wb.create_sheet('07口径与披露说明')
notes = [
 '1. 数据期间：财务数据截至2025-10-31；编制基准日2025-11-01；定稿截止2025-11-10。',
 '2. 数据口径：全部财务数据为确认收入口径（GMV扣除退款与平台费用后净额）；对外统一USD；原币已按2025-10均值FX折算。',
 '3. 时间窗："2025年"未加限定词=2025-01~10；"最新"=2025-10-31时点。',
 '4. 增长率：同比=本期÷上年同期-1；占比=渠道收入÷六渠道合计。',
 '5. 披露边界合规声明（MC-07/08）：本材料包未披露2026及以后财年预测具体数值、单一渠道/客户集中度细节、毛利率分产品敏感区间、达人合作名单与佣金率、未审计明细科目；全部"预计/目标"表述均标注"管理层预期，未经审计"。',
 '6. 来源标注：全部数据来自附件01底稿（版本2025-10-31）与附件02条款；编制规范MC-01~10。',
 '7. 版本：定稿版v1.0；引用核验结论=《B轮路演材料数据核验报告》（22条：通过10/不通过11/无法核验1）。',
]
for i, t in enumerate(notes, 1):
    ws.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, 'B轮融资路演材料数据包.xlsx'))

# ============ derived.json ============
json.dump(dict(
    asof=ASOF, cutoff=CUTOFF, deadline=DEADLINE,
    rev_fy24=REV_FY24, gmv_fy24=GMV_FY24, rev_ytd=REV_YTD, gmv_ytd=GMV_YTD,
    rev_yoy=round(REV_YOY, 2), ord_ytd=ORD_YTD, aov_ytd=round(AOV_YTD, 2),
    ch_ytd={k: round(v, 2) for k, v in CH_YTD.items()},
    ch_share={k: round(v, 2) for k, v in CH_SHARE.items()},
    ch_yoy={k: round(v, 1) for k, v in CH_YOY.items()},
    new_ch_share=round(CH_SHARE['TT']+CH_SHARE['ML']+CH_SHARE['TM'], 2),
    q3_rev=Q3_REV, rev_9m=REV_9M, net_9m=NET_9M, nm_9m=round(NET_9M/REV_9M*100, 2),
    fy24_gm=round(FY24_GM, 2), fy24_nm=round(FY24_NM, 2), cash=W.CASH_2025_10_31,
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

print('rev_fy24=', REV_FY24, 'rev_ytd=', REV_YTD, 'yoy=', round(REV_YOY, 2))
print('ord_ytd=', ORD_YTD, 'aov=', round(AOV_YTD, 2), 'cash=', CASH_LATEST)
for ch in W.CH_ORDER: print(ch, round(CH_YTD[ch]), f'{CH_SHARE[ch]:.1f}%', f'{CH_YOY[ch]:+.1f}%')
