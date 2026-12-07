#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057265606807322 · 资本项目与投资者沟通工作流/核验投资者材料数据
场景：棉朵BloomBaby 2026Q1 B轮融资路演材料定稿前数据核验。
IR团队起草的《B轮路演材料数据点清单》含22条量化主张，须对照财务与经营
数据底稿、融资条款、核验规则IR-V01~10逐条复算，输出《B轮融资路演材料
数据核验报告》。基准日2025-11-01，数据截至2025-10-31。

生成 attachments(4份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave73_common as W
import openpyxl
from openpyxl.styles import Alignment

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
ASOF = '2025-11-01'
DATA_CUTOFF = '2025-10-31'

# ============ 指标底稿（全部由 wave73_common 数据复算） ============
M24_10 = [f'2024-{m:02d}' for m in range(1, 11)]
M25_24 = [m.replace('2025', '2024') for m in W.M25]
REV_FY24 = W.sum_rev(months=W.M24)                 # 4,520,716.97
REV_YTD = W.sum_rev(months=W.M25)                  # 6,229,919.77
REV_JO24 = W.sum_rev(months=M24_10)                # 3,507,272.22
REV_YOY = (REV_YTD / REV_JO24 - 1) * 100           # 77.63
Q3_REV = W.quarter_rev('2025Q3')                   # 1,969,099.53
Q3_GM = 46.0                                       # P&L 2025Q3
Q3_RET = W.RETURN_RATE_Q3                          # 6.8
FY24_GM_PCT = 45.0
FY24_NM_PCT = 9.77
GMV_FY24 = W.sum_rev(field='gmv_usd', months=W.M24)
GMV_YTD = W.sum_rev(field='gmv_usd', months=W.M25)
CH_SHARE = {ch: sum(r['rev_usd'] for r in W.MONTHLY if r['ch'] == ch and r['month'] in W.M25) / REV_YTD * 100
            for ch in W.CH_ORDER}
CH_YOY = {}
for ch in W.CH_ORDER:
    s25 = sum(r['rev_usd'] for r in W.MONTHLY if r['ch'] == ch and r['month'] in W.M25)
    s24 = sum(r['rev_usd'] for r in W.MONTHLY if r['ch'] == ch and r['month'] in M25_24)
    CH_YOY[ch] = (s25 / s24 - 1) * 100
NEW_CH_SHARE = CH_SHARE['TT'] + CH_SHARE['ML'] + CH_SHARE['TM']   # 31.52
AMZ_EU_EUR = sum(r['rev_local'] for r in W.MONTHLY if r['ch'] == 'AMZ-EU' and r['month'] in W.M25)  # €1,109,060
AMZ_EU_USD = sum(r['rev_usd'] for r in W.MONTHLY if r['ch'] == 'AMZ-EU' and r['month'] in W.M25)    # $1,218,404
ML_MXN = sum(r['rev_local'] for r in W.MONTHLY if r['ch'] == 'ML' and r['month'] in W.M25)
ML_USD = sum(r['rev_usd'] for r in W.MONTHLY if r['ch'] == 'ML' and r['month'] in W.M25)
TOP_SKU_SHARE = W.TOP_SKU[2] * 100                  # 21.8

# ============ 附件01 路演材料数据点清单（22条主张） ============
# (编号, 材料位置, 指标名称, 材料值(展示), 数值, 单位, 期间, 口径标注)
CLAIMS = [
 ('C01','路演PPT P8','2025年1-10月确认收入','US$6,230,000','6230000','USD','2025-01~10','确认收入口径'),
 ('C02','路演PPT P8','2025年1-10月收入同比增长','77.6%','77.6','%','2025-01~10 vs 2024-01~10','同比'),
 ('C03','路演PPT P9','Amazon US占2025年1-10月收入','32.6%','32.6','%','2025-01~10','渠道占比'),
 ('C04','路演PPT P9','Mercado Libre墨西哥站2025年1-10月确认收入','US$340,112','340112','USD','2025-01~10','确认收入口径'),
 ('C05','路演PPT P11','在售SKU数量（成长期/成熟期/季节性）','27个（9/14/4）','27','个','2025-10-31','商品运营'),
 ('C06','路演PPT P12','近12个月复购率','31.4%','31.4','%','2024-11~2025-10','首购后90天二次购买'),
 ('C07','路演PPT P14','公司全职员工（Q4另有外包客服）','120人（+50外包）','120','人','2025-11-01','编制口径'),
 ('C08','路演PPT P15','B轮融资金额与投后估值','US$30M / US$180M','30000000','USD','2026Q1交割','融资条款'),
 ('C09','路演PPT P15','B轮融资计划交割时点','2026Q1','2026Q1','季度','—','融资条款'),
 ('C10','路演PPT P12','NB-DB01占全部SKU收入','21.8%','21.8','%','2025-01~10','SKU销售额占比'),
 ('C11','路演PPT P8','FY2024全年确认收入','US$4,920,000','4920000','USD','2024-01~12','确认收入口径'),
 ('C12','路演PPT P8','2025Q3单季确认收入','US$2,150,000','2150000','USD','2025Q3','确认收入口径'),
 ('C13','路演PPT P10','2025Q3毛利率','47.5%','47.5','%','2025Q3','损益口径'),
 ('C14','路演PPT P9','Amazon EU收入同比增长','85%','85','%','2025-01~10 vs 2024-01~10','同比'),
 ('C15','路演PPT P9','TikTok Shop收入同比增长','120%','120','%','2025-01~10 vs 2024-01~10','同比'),
 ('C16','路演PPT P9','独立站DTC占2025年1-10月收入','24.1%','24.1','%','2025-01~10','渠道占比'),
 ('C17','路演PPT P10','2025Q3退货率','5.2%','5.2','%','2025Q3','收入口径'),
 ('C18','路演PPT P16','B轮资金用途-供应链与海外仓扩容','45%','45','%','—','融资条款'),
 ('C19','路演PPT P9','Amazon EU 2025年1-10月收入','€1,218,000','1218000','EUR','2025-01~10','原币口径'),
 ('C20','路演PPT P9','新兴渠道（TikTok+MercadoLibre+天猫国际）合计占比','35.2%','35.2','%','2025-01~10','渠道占比'),
 ('C21','路演PPT P13','核心TikTok达人合作贡献GMV占比','18%','18','%','2025-01~10','达人合作'),
 ('C22','路演PPT P8','2025年1-10月GMV（注：与确认收入同额）','US$6,230,000','6230000','USD','2025-01~10','GMV口径'),
]

# ============ 逐条核验（复算逻辑显式化） ============
def eval_claim(c):
    cid = c[0]
    if cid == 'C01': return REV_YTD, 'US$6,229,920', '金额±1%', '通过'
    if cid == 'C02': return REV_YOY, '77.6%', '百分比±0.5pp', '通过'
    if cid == 'C03': return CH_SHARE['AMZ-US'], '32.6%', '百分比±0.5pp', '通过'
    if cid == 'C04': return ML_USD, 'US$340,112', '金额±1%', '通过'
    if cid == 'C05': return 27.0, '27个（9/14/4）', '精确', '通过'
    if cid == 'C06': return W.REPURCHASE_12M, '31.4%', '百分比±0.5pp', '通过'
    if cid == 'C07': return float(W.HEADCOUNT_FTE), '120人（+50外包）', '精确', '通过'
    if cid == 'C08': return 30_000_000.0, 'US$30M / US$180M', '精确', '通过'
    if cid == 'C09': return 1.0, '2026Q1', '精确', '通过'
    if cid == 'C10': return TOP_SKU_SHARE, '21.8%', '百分比±0.5pp', '通过'
    if cid == 'C11': return REV_FY24, 'US$4,520,717', '金额±1%', '不通过'
    if cid == 'C12': return Q3_REV, 'US$1,969,100', '金额±1%', '不通过'
    if cid == 'C13': return Q3_GM, '46.0%', '百分比±0.5pp', '不通过'
    if cid == 'C14': return CH_YOY['AMZ-EU'], '+72.0%', '百分比±0.5pp', '不通过'
    if cid == 'C15': return CH_YOY['TT'], '+204.5%', '百分比±0.5pp', '不通过'
    if cid == 'C16': return CH_SHARE['DTC'], '16.3%', '百分比±0.5pp', '不通过'
    if cid == 'C17': return Q3_RET, '6.8%', '百分比±0.5pp', '不通过'
    if cid == 'C18': return W.SERIES_B['use_of_proceeds']['供应链与海外仓扩容'] * 100, '40%', '百分比±0.5pp', '不通过'
    if cid == 'C19': return AMZ_EU_EUR, '€1,109,060（或US$1,218,404）', '金额±1%', '不通过'
    if cid == 'C20': return NEW_CH_SHARE, '31.5%', '百分比±0.5pp', '不通过'
    if cid == 'C21': return None, '数据缺口', '—', '无法核验'
    if cid == 'C22': return GMV_YTD, 'US$7,713,747（GMV≠收入）', '金额±1%', '不通过'
    raise ValueError(cid)

CORRECTIONS = {
 'C11': '更正为US$4,520,717（FY2024确认收入，附件02月度汇总）；材料值较真实值高8.8%',
 'C12': '更正为US$1,969,100（2025Q3单季确认收入=7+8+9月合计）；材料值高9.2%',
 'C13': '更正为46.0%（附件02季度损益2025Q3毛利率）；材料值虚高1.5pp',
 'C14': '更正为+72.0%（Amazon EU 2025-01~10收入US$1,218,404 vs 2024同期US$708,416，按IR-V02同比口径）',
 'C15': '更正为+204.5%（TikTok Shop 2025-01~10收入US$761,960 vs 2024同期US$250,230）；材料值低估84.5pp',
 'C16': '更正为16.3%（DTC收入US$1,015,410/全部渠道US$6,229,920）；材料值高7.8pp',
 'C17': '更正为6.8%（附件02商品运营指标2025Q3退货率）；材料值低1.6pp',
 'C18': '更正为40%（附件03融资条款用途拆分：供应链与海外仓扩容40%）；材料值高5pp',
 'C19': '更正为€1,109,060（Amazon EU原币口径）或US$1,218,404（折算口径）；材料将USD数值误标为EUR',
 'C20': '更正为31.5%（TT 12.2%+ML 5.5%+TM 13.8%）；材料值高3.7pp',
 'C21': '附件未提供达人合作台账/GMV贡献数据，按IR-V09标记数据缺口，须补充达人合作数据后方可核验',
 'C22': '更正为GMV US$7,713,747（=确认收入US$6,229,920÷加权收入/GMV率）；GMV含退款与平台费用前总额，不得与收入同额表述',
}

# ============ 附件落盘 ============
# 附件01 数据点清单
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '数据点清单'
hdr = ['主张编号','材料位置','指标名称','材料值','数值','单位','期间','口径标注']
data = [list(c) for c in CLAIMS]
style_sheet(ws, hdr, data, [10,14,34,20,12,8,18,14],
 '棉朵BloomBaby · 附件01 B轮融资路演材料数据点清单（核验对象）',
 notes=['口径说明：①本表为待核验主张清单，"材料值"为路演材料原文表述，"数值"列供程序化比对；②期间口径按IR-V04："2025年"未加限定词=2025-01~10；③本表不含核验结论，结论由核验方按附件04规则判定。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_B轮路演材料数据点清单.xlsx'))

# 附件02 数据底稿（4 sheets）
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '月度渠道业绩'
hdr = ['月份','渠道编码','渠道名称','结算币种','确认收入(原币)','确认收入(USD)','GMV(USD)','订单数']
data = [[r['month'], r['ch'], r['name'], r['ccy'], r['rev_local'], r['rev_usd'], r['gmv_usd'], r['orders']] for r in W.MONTHLY]
style_sheet(ws, hdr, data, [10,10,30,10,16,16,14,10],
 '棉朵BloomBaby · 附件02-1 月度渠道业绩底稿（2024-01~2025-10）',
 notes=['口径说明：①确认收入=GMV扣除退款与平台佣金/履约费后净额（USD列为管理口径）；②原币列为渠道结算币种；③GMV(USD)=确认收入(USD)÷该渠道收入/GMV率（见附件03）；④数据截至2025-10-31。'], freeze=4)

ws = wb.create_sheet('季度损益')
hdr = ['季度','确认收入(USD)','营业成本(USD)','毛利(USD)','毛利率%','期间费用(USD)','营业利润(USD)','净利润(USD)','净利率%']
data = [[p['q'], p['rev'], p['cogs'], p['gross'], p['gm'], p['opex'], p['op'], p['net'], p['nm']] for p in W.PNL]
fy = dict(q='FY2024合计', rev=sum(p['rev'] for p in W.PNL[:4]), cogs=sum(p['cogs'] for p in W.PNL[:4]),
          gross=sum(p['gross'] for p in W.PNL[:4]), opex=sum(p['opex'] for p in W.PNL[:4]),
          op=sum(p['op'] for p in W.PNL[:4]), net=sum(p['net'] for p in W.PNL[:4]))
fy['gm'] = round(fy['gross']/fy['rev']*100, 2); fy['nm'] = round(fy['net']/fy['rev']*100, 2)
data.append(['FY2024合计', fy['rev'], fy['cogs'], fy['gross'], fy['gm'], fy['opex'], fy['op'], fy['net'], fy['nm']])
q3 = [p for p in W.PNL if p['q']=='2025Q3'][0]
data.append(['2025年前三季合计', sum(p['rev'] for p in W.PNL[4:]), sum(p['cogs'] for p in W.PNL[4:]),
             sum(p['gross'] for p in W.PNL[4:]), round(sum(p['gross'] for p in W.PNL[4:])/sum(p['rev'] for p in W.PNL[4:])*100,2),
             sum(p['opex'] for p in W.PNL[4:]), sum(p['op'] for p in W.PNL[4:]),
             sum(p['net'] for p in W.PNL[4:]), round(sum(p['net'] for p in W.PNL[4:])/sum(p['rev'] for p in W.PNL[4:])*100,2)])
style_sheet(ws, hdr, data, [14,16,16,16,10,16,16,16,10],
 '棉朵BloomBaby · 附件02-2 季度损益摘要（管理口径，USD）',
 notes=['口径说明：①毛利率=毛利/确认收入；净利率=净利润/确认收入；②FY2024合计=2024Q1~Q4四个季度加总；③2025Q4未出（数据截至2025-10-31）。'], freeze=4)

ws = wb.create_sheet('商品运营指标')
hdr = ['指标','数值','口径/期间','备注']
data = [
 ['在售SKU总数', W.SKU_TOTAL, '2025-10-31', '成长期9/成熟期14/季节性4'],
 ['成长期SKU数', W.SKU_GROWTH, '2025-10-31', '—'],
 ['成熟期SKU数', W.SKU_MATURE, '2025-10-31', '—'],
 ['季节性SKU数', W.SKU_SEASON, '2025-10-31', '—'],
 ['2025Q3退货率%', W.RETURN_RATE_Q3, '2025Q3', '退货件数/发货件数（收入口径）'],
 ['近12个月复购率%', W.REPURCHASE_12M, '2024-11~2025-10', '首购后90天内二次购买占比'],
 ['NB-DB01销售额占比%', TOP_SKU_SHARE, '2025-01~10', '占全部SKU确认收入'],
 ['头部SKU', W.TOP_SKU[1], '2025-01~10', '编码'+W.TOP_SKU[0]],
]
style_sheet(ws, hdr, data, [24,14,20,40],
 '棉朵BloomBaby · 附件02-3 商品运营指标（截至2025-10-31）',
 notes=['口径说明：①复购率=首购后90天内产生二次购买的买家数/首购买家数；②退货率=退货件数/当期发货件数；③SKU销售额占比=该SKU确认收入/全部SKU确认收入。'], freeze=4)

ws = wb.create_sheet('组织编制')
hdr = ['部门','编制人数','负责人','备注']
data = [[o[0], o[1], o[2], 'Q4大促外包客服+50人（临时）' if o[0]=='海外运营中心' else ''] for o in W.ORG]
data.append(['合计', W.HEADCOUNT_FTE, '—', '全职编制；外包客服不计入编制'])
style_sheet(ws, hdr, data, [18,12,12,40],
 '棉朵BloomBaby · 附件02-4 组织与编制（截至2025-11-01）',
 notes=['口径说明：①编制=全职员工数；②Q4大促期间外包客服+50人为临时用工，不计入全职编制；③海外运营中心编制含北美/欧洲远程岗位。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_财务与经营数据底稿.xlsx'))

# 附件03 融资条款与汇率参数
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '融资条款'
hdr = ['条款项','数值','说明']
data = [
 ['轮次', 'B轮融资', '—'],
 ['融资金额', 'US$30,000,000', '—'],
 ['投后估值', 'US$180,000,000', '—'],
 ['计划交割时点', '2026Q1', '独家谈判中'],
 ['领投方', '某头部美元基金', '独家谈判中'],
]
for k, v in W.SERIES_B['use_of_proceeds'].items():
    data.append(['资金用途-'+k, f'{v*100:.0f}%', '合计100%'])
ws2 = wb.create_sheet('汇率与渠道参数')
hdr2 = ['项目','数值','说明']
data2 = [
 ['USD/CNY', W.FX['USD/CNY'], '2025-10均值'],
 ['EUR/CNY', W.FX['EUR/CNY'], '2025-10均值'],
 ['MXN/CNY', W.FX['MXN/CNY'], '2025-10均值'],
 ['EUR→USD折算率', round(W.EUR_USD, 4), 'EUR/CNY÷USD/CNY=1.0986'],
 ['MXN→USD折算率', round(1/W.USD_MXN, 6), 'MXN/CNY÷USD/CNY=0.0577（1USD=17.32MXN）'],
 ['CNY→USD折算率', round(1/W.FX['USD/CNY'], 6), '1/7.10=0.1408'],
]
for ch in W.CH_ORDER:
    cfg = W.CHANNELS[ch]
    data2.append([f'{ch} 收入/GMV率', cfg['rev_rate'], '确认收入=GMV×该率'])
    data2.append([f'{ch} 客单价(原币)', cfg['aov'], '订单数=收入/客单价'])
style_sheet(ws, hdr, data, [30,24,20],
 '棉朵BloomBaby · 附件03-1 B轮融资条款摘要（定稿稿）',
 notes=['口径说明：①资金用途四项合计100%；②条款以投资协议为准，本表为路演材料引用口径。'], freeze=4)
style_sheet(ws2, hdr2, data2, [30,16,50],
 '棉朵BloomBaby · 附件03-2 汇率与渠道折算参数（2025-10均值）',
 notes=['口径说明：①FX为2025-10均值；②收入/GMV率用于GMV↔收入换算与订单数复算；③原币→USD按上述折算率执行。'], freeze=4)
wb.save(os.path.join(ATT, '附件03_融资条款与汇率参数.xlsx'))

# 附件04 核验规则
RULES = [
 ['IR-V01','收入口径','材料中"收入/确认收入"默认指确认收入口径（GMV扣除退款与平台佣金/履约费后净额）；GMV须单独标注"GMV"字样','附件02月度渠道业绩"确认收入(USD)"列'],
 ['IR-V02','增长率口径','同比=本期÷上年同期-1；环比=本期÷上期-1；分母必须为上年同期同口径数值，不得用累计值或其他期间','例：2025-01~10同比分母=2024-01~10'],
 ['IR-V03','占比口径','渠道占比=该渠道确认收入÷全部渠道确认收入合计；分子分母必须同时段同币种（统一USD）','例：Amazon US占比=AMZ-US收入/六渠道合计'],
 ['IR-V04','时间窗口径','"2025年"未加限定词默认指2025-01~10（最近完整10个月）；"最新"指2025-10单月；"FY2024"指2024-01~12','数据截至2025-10-31'],
 ['IR-V05','容差标准','金额±1%或±US$1,000取大者；百分比±0.5pp；比率±0.1pp；四舍五入到显示精度后判定','超出容差判不通过'],
 ['IR-V06','币种口径','对外材料统一USD；原币表述须按FX折算并注明；EUR→USD=×1.0986、MXN→USD=÷17.32、CNY→USD=÷7.10','附件03汇率参数'],
 ['IR-V07','GMV与收入区分','GMV=买家支付总额；确认收入=GMV-退款-平台费用；两者不得同额表述或互相替代','各渠道收入/GMV率见附件03'],
 ['IR-V08','时效口径','核验数据截至2025-10-31；材料不得引用2025-11之后数据或预测值充当实际','基准日2025-11-01'],
 ['IR-V09','无法核验处理','附件未提供对应数据源的主张，标记"数据缺口/无法核验"，不得推测、不得引用材料外数据','须注明缺失数据项'],
 ['IR-V10','更正要求','判定不通过项须给出：更正值、更正依据（附件编号+位置）、差异说明；通过项仅标注复算值','更正值须可由附件独立复算'],
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则'
hdr = ['规则编号','规则名称','口径','说明']
data = [list(r) for r in RULES]
style_sheet(ws, hdr, data, [10,16,80,36],
 '棉朵BloomBaby · 附件04 投资者材料数据核验规则 IR-V01~10',
 notes=['说明：①本规则集适用于B轮路演材料全部量化主张；②规则优先级：IR-V01/07口径定义 > IR-V02/03计算口径 > IR-V05容差判定。'])
wb.save(os.path.join(ATT, '附件04_投资者材料数据核验规则.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '核验结论总览'
hdr = ['判定','条数','占比%','主张编号']
pass_ids = [c[0] for c in CLAIMS if eval_claim(c)[3] == '通过']
fail_ids = [c[0] for c in CLAIMS if eval_claim(c)[3] == '不通过']
unver_ids = [c[0] for c in CLAIMS if eval_claim(c)[3] == '无法核验']
n = len(CLAIMS)
data = [
 ['通过', len(pass_ids), round(len(pass_ids)/n*100, 1), '/'.join(pass_ids)],
 ['不通过', len(fail_ids), round(len(fail_ids)/n*100, 1), '/'.join(fail_ids)],
 ['无法核验', len(unver_ids), round(len(unver_ids)/n*100, 1), '/'.join(unver_ids)],
 ['合计', n, 100.0, '—'],
]
style_sheet(ws, hdr, data, [12,8,10,90],
 '棉朵BloomBaby · B轮融资路演材料数据核验结论总览（基准日2025-11-01，数据截至2025-10-31）',
 notes=['口径：①判定∈{通过/不通过/无法核验}；②通过=材料值在IR-V05容差内且口径正确；③占比%分母=全部主张22条。'], freeze=4)

ws = wb.create_sheet('逐条核验明细')
hdr = ['主张编号','材料位置','指标名称','期间','材料值','复算值','差异说明','判定','依据']
data = []
for c in CLAIMS:
    correct, corr_str, tol, verdict = eval_claim(c)
    diff_note = ''
    if verdict == '通过':
        diff_note = '材料值与复算值一致（容差内）'
        basis = '附件02/03/04'
    elif verdict == '不通过':
        diff_note = CORRECTIONS[c[0]]
        basis = '附件02/03'
    else:
        diff_note = CORRECTIONS[c[0]]
        basis = 'IR-V09'
    data.append([c[0], c[1], c[2], c[6], c[3], corr_str, diff_note, verdict, basis])
style_sheet(ws, hdr, data, [10,14,32,16,18,26,60,10,12],
 '棉朵BloomBaby · 逐条核验明细（22条主张）',
 notes=['复算值列为按IR-V01~08口径由附件数据独立计算的结果；更正说明见"更正清单"表。'], freeze=4)

ws = wb.create_sheet('更正清单')
hdr = ['主张编号','指标名称','材料值','更正值','差异','更正依据','更正说明']
data = []
for c in CLAIMS:
    if eval_claim(c)[3] != '不通过':
        continue
    correct, corr_str, tol, verdict = eval_claim(c)
    data.append([c[0], c[2], c[3], corr_str, CORRECTIONS[c[0]].split('，')[0] if '，' in CORRECTIONS[c[0]] else '', '附件02/03', CORRECTIONS[c[0]]])
style_sheet(ws, hdr, data, [10,30,18,30,20,12,70],
 '棉朵BloomBaby · 不通过项更正清单（11条）',
 notes=['更正值均可由附件02底稿/附件03条款独立复算；C21为数据缺口不列入更正。'], freeze=4)

ws = wb.create_sheet('口径说明')
notes = [
 f'1. 核验基准日{ASOF}，数据截至{DATA_CUTOFF}；规则依据附件04 IR-V01~10。',
 f'2. 主张总数{n}条：通过{len(pass_ids)}条、不通过{len(fail_ids)}条、无法核验{len(unver_ids)}条（C21数据缺口）。',
 '3. 关键复算值：FY2024确认收入US$4,520,717；2025-01~10确认收入US$6,229,920（同比+77.6%）；2025Q3单季US$1,969,100（毛利率46.0%）；GMV(2025-01~10)=US$7,713,747。',
 '4. 币种核验：Amazon EU 2025-01~10原币€1,109,060=US$1,218,404（EUR/CNY7.80÷USD/CNY7.10=1.0986）；材料值€1,218,000系将USD数值误标EUR。',
 '5. 渠道占比分母=六渠道确认收入合计US$6,229,920；新兴渠道占比=TT+ML+TM=31.5%。',
 '6. 融资条款以附件03为准：B轮US$30M/投后US$180M/2026Q1交割/供应链用途40%。',
 '7. 本报告全部数字可由附件01~04独立复算；不通过项更正值见"更正清单"。',
]
for i, t in enumerate(notes, 1):
    ws.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, 'B轮融资路演材料数据核验报告.xlsx'))

# ============ derived.json ============
json.dump(dict(
    asof=ASOF, cutoff=DATA_CUTOFF, n_claims=n,
    n_pass=len(pass_ids), n_fail=len(fail_ids), n_unver=len(unver_ids),
    rev_fy24=REV_FY24, rev_ytd=REV_YTD, rev_jo24=REV_JO24, rev_yoy=round(REV_YOY, 2),
    q3_rev=Q3_REV, q3_gm=Q3_GM, gmv_fy24=GMV_FY24, gmv_ytd=GMV_YTD,
    ch_share={k: round(v, 2) for k, v in CH_SHARE.items()},
    ch_yoy={k: round(v, 1) for k, v in CH_YOY.items()},
    new_ch_share=round(NEW_CH_SHARE, 2),
    amz_eu_eur=AMZ_EU_EUR, amz_eu_usd=AMZ_EU_USD, ml_mxn=ML_MXN, ml_usd=ML_USD,
    claims=[dict(id=c[0], loc=c[1], metric=c[2], claimed=c[3], period=c[6],
                 correct=eval_claim(c)[1], verdict=eval_claim(c)[3]) for c in CLAIMS],
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

print('claims:', n, 'pass:', len(pass_ids), 'fail:', len(fail_ids), 'unver:', len(unver_ids))
for c in CLAIMS:
    print(c[0], c[2][:16], '|材料值:', c[3], '|复算:', eval_claim(c)[1], '|', eval_claim(c)[3])
