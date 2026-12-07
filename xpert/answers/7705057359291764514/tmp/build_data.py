#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057359291764514 · 资本项目与投资者沟通工作流/核验投资者材料数据
场景：棉朵BloomBaby《2025年第三季度投资者更新报告》对既有投资人披露前的数据核验。
Q3更新含23条量化主张，须按口径与核验规则IU-Q01~10逐条复算，并与Q2报告披露数
做一致性核对，输出《2025Q3投资者更新数据核验报告》。基准日2025-11-01。

与任务7705057265606807322同一数据宇宙（wave73_common），此处聚焦季度口径：
单季vs累计、环比vs同比、时点vs时段、上期披露一致性。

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
Q3_END = '2025-09-30'

# ============ 指标底稿（wave73_common 复算） ============
Q3 = ['2025-07', '2025-08', '2025-09']
Q3P = ['2024-07', '2024-08', '2024-09']
Q2 = ['2025-04', '2025-05', '2025-06']
REV_Q3 = W.quarter_rev('2025Q3')                 # 1,969,099.53
REV_Q2 = W.quarter_rev('2025Q2')                 # 1,842,525.36
REV_Q3P = W.quarter_rev('2024Q3')                # 1,097,559.93
QOQ = (REV_Q3 / REV_Q2 - 1) * 100                # 6.87
YOY = (REV_Q3 / REV_Q3P - 1) * 100               # 79.41
REV_H1 = W.quarter_rev('2025Q1') + REV_Q2        # 3,569,187.50
REV_9M = sum(p['rev'] for p in W.PNL[4:])        # 5,538,287.03
NET_9M = sum(p['net'] for p in W.PNL[4:])        # 573,766.36
NM_9M = NET_9M / REV_9M * 100                    # 10.36
Q3_PNL = [p for p in W.PNL if p['q'] == '2025Q3'][0]
ORD_Q3 = W.quarter_orders('2025Q3')              # 31,916
AOV_Q3 = REV_Q3 / ORD_Q3                         # 61.70
GMV_Q3 = W.quarter_gmv('2025Q3')                 # 2,436,785.05
CASH_Q3 = W.CASH_Q['2025Q3']                     # 5,430,000
CASH_OCT = W.CASH_2025_10_31                     # 5,610,000
CH_Q3 = {ch: sum(r['rev_usd'] for r in W.MONTHLY if r['ch'] == ch and r['month'] in Q3) for ch in W.CH_ORDER}
CH_Q3_SHARE = {ch: CH_Q3[ch] / REV_Q3 * 100 for ch in W.CH_ORDER}
CH_Q3_YOY = {}
for ch in W.CH_ORDER:
    s3p = sum(r['rev_usd'] for r in W.MONTHLY if r['ch'] == ch and r['month'] in Q3P)
    CH_Q3_YOY[ch] = (CH_Q3[ch] / s3p - 1) * 100
AMZ_EU_Q3_EUR = sum(r['rev_local'] for r in W.MONTHLY if r['ch'] == 'AMZ-EU' and r['month'] in Q3)   # €357,250
ML_Q3_MXN = sum(r['rev_local'] for r in W.MONTHLY if r['ch'] == 'ML' and r['month'] in Q3)           # MXN1,863,560
ML_Q3_USD = CH_Q3['ML']                                                                          # 107,614.03

# ============ 附件01 Q3更新数据点清单（23条主张） ============
# (编号, 材料位置, 指标名称, 材料值, 数值, 单位, 期间, 口径标注)
CLAIMS = [
 ('Q01','更新报告P2','2025Q3单季确认收入','US$1,969,100','1969100','USD','2025Q3','单季口径'),
 ('Q02','更新报告P2','2025Q3收入同比增长','79.4%','79.4','%','2025Q3 vs 2024Q3','同比'),
 ('Q03','更新报告P2','2025年前三季累计确认收入','US$5,538,287','5538287','USD','2025-01~09','累计口径'),
 ('Q04','更新报告P3','2025-09-30货币资金余额','US$5,430,000','5430000','USD','2025-09-30','时点值'),
 ('Q05','更新报告P3','2025Q3订单量','31,916单','31916','单','2025Q3','时段值'),
 ('Q06','更新报告P3','2025-10-31货币资金余额（补充披露）','US$5,610,000','5610000','USD','2025-10-31','时点值'),
 ('Q07','更新报告P4','2025年前三季净利润','US$573,766','573766','USD','2025-01~09','累计口径'),
 ('Q08','更新报告P4','2025Q3毛利率','46.0%','46.0','%','2025Q3','损益口径'),
 ('Q09','更新报告P5','TikTok Shop 2025Q3收入同比','207.0%','207.0','%','2025Q3 vs 2024Q3','同比'),
 ('Q10','更新报告P5','Amazon EU 2025Q3确认收入（原币）','€357,250','357250','EUR','2025Q3','原币口径'),
 ('Q11','更新报告P6','2025H1收入与Q2报告披露一致性','US$3,569,188（Q2披露US$3,570,000）','3569188','USD','2025H1','重述核对'),
 ('Q12','更新报告P2','2025Q3收入环比增长','12.4%','12.4','%','2025Q3 vs 2025Q2','环比'),
 ('Q13','更新报告P2','2025Q3单季确认收入','US$5,538,287','5538287','USD','2025Q3','单季口径'),
 ('Q14','更新报告P3','2025-09-30货币资金余额','US$5,610,000','5610000','USD','2025-09-30','时点值'),
 ('Q15','更新报告P5','Amazon US占2025Q3收入','36.8%','36.8','%','2025Q3','渠道占比'),
 ('Q16','更新报告P5','2025Q3 GMV（与确认收入同额）','US$1,969,100','1969100','USD','2025Q3','GMV口径'),
 ('Q17','更新报告P4','2025年前三季净利率','12.8%','12.8','%','2025-01~09','累计口径'),
 ('Q18','更新报告P3','2025Q3客单价','US$58.20','58.2','USD','2025Q3','收入/订单'),
 ('Q19','更新报告P4','2025Q3退货率','4.9%','4.9','%','2025Q3','收入口径'),
 ('Q20','更新报告P2','2025H1累计确认收入','US$3,720,000','3720000','USD','2025H1','累计口径'),
 ('Q21','更新报告P6','2025-09-30全职员工数','126人','126','人','2025-09-30','编制口径'),
 ('Q22','更新报告P5','Mercado Libre墨西哥站2025Q3确认收入','US$186,356','186356','USD','2025Q3','确认收入口径'),
 ('Q23','更新报告P7','2025Q3独立站自然流量占比','62%','62','%','2025Q3','流量口径'),
]

def eval_claim(c):
    cid = c[0]
    if cid == 'Q01': return REV_Q3, 'US$1,969,100', '金额±1%', '通过'
    if cid == 'Q02': return YOY, '+79.4%', '百分比±0.5pp', '通过'
    if cid == 'Q03': return REV_9M, 'US$5,538,287', '金额±1%', '通过'
    if cid == 'Q04': return float(CASH_Q3), 'US$5,430,000', '精确', '通过'
    if cid == 'Q05': return float(ORD_Q3), '31,916单', '精确', '通过'
    if cid == 'Q06': return float(CASH_OCT), 'US$5,610,000', '精确', '通过'
    if cid == 'Q07': return NET_9M, 'US$573,766', '金额±1%', '通过'
    if cid == 'Q08': return Q3_PNL['gm'], '46.0%', '百分比±0.5pp', '通过'
    if cid == 'Q09': return CH_Q3_YOY['TT'], '+207.0%', '百分比±0.5pp', '通过'
    if cid == 'Q10': return AMZ_EU_Q3_EUR, '€357,250', '金额±1%', '通过'
    if cid == 'Q11': return REV_H1, 'US$3,569,188（与Q2披露US$3,570,000差异容差内）', '金额±1%', '通过'
    if cid == 'Q12': return QOQ, '+6.9%', '百分比±0.5pp', '不通过'
    if cid == 'Q13': return REV_Q3, 'US$1,969,100（前三季累计US$5,538,287不得冒充单季）', '金额±1%', '不通过'
    if cid == 'Q14': return float(CASH_Q3), 'US$5,430,000（2025-10-31余额US$5,610,000不得冒充季末）', '精确', '不通过'
    if cid == 'Q15': return CH_Q3_SHARE['AMZ-US'], '32.0%', '百分比±0.5pp', '不通过'
    if cid == 'Q16': return GMV_Q3, 'US$2,436,785（GMV≠收入）', '金额±1%', '不通过'
    if cid == 'Q17': return NM_9M, '10.4%', '百分比±0.5pp', '不通过'
    if cid == 'Q18': return AOV_Q3, 'US$61.70', '金额±1%', '不通过'
    if cid == 'Q19': return W.RETURN_RATE_Q3, '6.8%', '百分比±0.5pp', '不通过'
    if cid == 'Q20': return REV_H1, 'US$3,569,188', '金额±1%', '不通过'
    if cid == 'Q21': return float(W.HEADCOUNT_FTE), '120人', '精确', '不通过'
    if cid == 'Q22': return ML_Q3_USD, 'US$107,614（MXN1,863,560÷17.32）', '金额±1%', '不通过'
    if cid == 'Q23': return None, '数据缺口', '—', '无法核验'
    raise ValueError(cid)

CORRECTIONS = {
 'Q12': '更正为+6.9%（Q3收入US$1,969,100÷Q2收入US$1,842,525-1，IR-U02环比口径）；材料值高估5.5pp',
 'Q13': '更正为US$1,969,100（2025Q3单季=7~9月合计）；材料值US$5,538,287系前三季累计数冒充单季，违反IU-Q01',
 'Q14': '更正为US$5,430,000（2025-09-30季末余额）；材料值US$5,610,000系2025-10-31时点数冒充季末，违反IU-Q04',
 'Q15': '更正为32.0%（AMZ-US Q3收入US$629,870÷Q3全部渠道US$1,969,100）；材料值高4.8pp',
 'Q16': '更正为GMV US$2,436,785（确认收入US$1,969,100÷加权收入/GMV率）；GMV含退款与平台费用前总额，不得与收入同额（IU-U07）',
 'Q17': '更正为10.4%（前三季净利US$573,766÷前三季收入US$5,538,287）；材料值高2.4pp',
 'Q18': '更正为US$61.70（Q3收入US$1,969,100÷订单31,916）；材料值低5.7%',
 'Q19': '更正为6.8%（附件02商品运营指标2025Q3退货率）；材料值低1.9pp',
 'Q20': '更正为US$3,569,188（H1=Q1 US$1,726,662+Q2 US$1,842,525）；材料值高4.2%',
 'Q21': '更正为120人（附件02组织编制全职口径；Q4外包客服+50人不计编制）；材料值高6人',
 'Q22': '更正为US$107,614（MXN1,863,560÷17.32=USD/MXN）；材料值US$186,356系将MXN数值误除以10标为USD，违反IU-U06',
 'Q23': '附件未提供流量来源数据，按IU-U09标记数据缺口，须补充独立站流量结构数据后方可核验',
}

# ============ 附件落盘 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '数据点清单'
hdr = ['主张编号','材料位置','指标名称','材料值','数值','单位','期间','口径标注']
data = [list(c) for c in CLAIMS]
style_sheet(ws, hdr, data, [10,14,34,26,12,8,18,14],
 '棉朵BloomBaby · 附件01 2025Q3投资者更新数据点清单（核验对象）',
 notes=['口径说明：①本表为待核验主张清单，"材料值"为更新报告原文表述；②"2025Q3"=2025-07~09单季，"前三季/YTD"=2025-01~09累计，"2025年"未加限定词=2025-01~10（最近完整10个月）；③本表不含核验结论。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_2025Q3投资者更新数据点清单.xlsx'))

# 附件02 数据底稿（5 sheets，含货币资金）
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '月度渠道业绩'
hdr = ['月份','渠道编码','渠道名称','结算币种','确认收入(原币)','确认收入(USD)','GMV(USD)','订单数']
data = [[r['month'], r['ch'], r['name'], r['ccy'], r['rev_local'], r['rev_usd'], r['gmv_usd'], r['orders']] for r in W.MONTHLY]
style_sheet(ws, hdr, data, [10,10,30,10,16,16,14,10],
 '棉朵BloomBaby · 附件02-1 月度渠道业绩底稿（2024-01~2025-10）',
 notes=['口径说明：①确认收入=GMV扣除退款与平台佣金/履约费后净额；②原币列为渠道结算币种；③GMV(USD)=确认收入(USD)÷该渠道收入/GMV率；④数据截至2025-10-31。'], freeze=4)

ws = wb.create_sheet('季度损益')
hdr = ['季度','确认收入(USD)','营业成本(USD)','毛利(USD)','毛利率%','期间费用(USD)','营业利润(USD)','净利润(USD)','净利率%']
data = [[p['q'], p['rev'], p['cogs'], p['gross'], p['gm'], p['opex'], p['op'], p['net'], p['nm']] for p in W.PNL]
style_sheet(ws, hdr, data, [14,16,16,16,10,16,16,16,10],
 '棉朵BloomBaby · 附件02-2 季度损益摘要（管理口径，USD）',
 notes=['口径说明：①毛利率=毛利/确认收入；净利率=净利润/确认收入；②2025Q4未出（数据截至2025-10-31）。'], freeze=4)

ws = wb.create_sheet('货币资金')
hdr = ['时点','货币资金余额(USD)','口径说明']
data = [[q+'末', v, '银行存款+第三方支付备付金（不含受限资金）'] for q, v in W.CASH_Q.items()]
data.append(['2025-10-31', W.CASH_2025_10_31, 'Q3末余额+10月经营净现金流约+180,000'])
style_sheet(ws, hdr, data, [14,22,56],
 '棉朵BloomBaby · 附件02-3 货币资金余额（季末时点值）',
 notes=['口径说明：①货币资金为时点值（季末/指定日），非时段累计；②2025-09-30与2025-10-31为两个不同时点，不得互换（IU-U04）。'], freeze=4)

ws = wb.create_sheet('商品运营指标')
hdr = ['指标','数值','口径/期间','备注']
data = [
 ['在售SKU总数', W.SKU_TOTAL, '2025-10-31', '成长期9/成熟期14/季节性4'],
 ['2025Q3退货率%', W.RETURN_RATE_Q3, '2025Q3', '退货件数/发货件数（收入口径）'],
 ['近12个月复购率%', W.REPURCHASE_12M, '2024-11~2025-10', '首购后90天内二次购买占比'],
 ['NB-DB01销售额占比%', W.TOP_SKU[2]*100, '2025-01~10', '占全部SKU确认收入'],
]
style_sheet(ws, hdr, data, [24,14,20,40],
 '棉朵BloomBaby · 附件02-4 商品运营指标（截至2025-10-31）',
 notes=['口径说明：①复购率=首购后90天内二次购买买家数/首购买家数；②退货率=退货件数/当期发货件数。'], freeze=4)

ws = wb.create_sheet('组织编制')
hdr = ['部门','编制人数','负责人','备注']
data = [[o[0], o[1], o[2], 'Q4大促外包客服+50人（临时）' if o[0]=='海外运营中心' else ''] for o in W.ORG]
data.append(['合计', W.HEADCOUNT_FTE, '—', '全职编制；外包客服不计入编制'])
style_sheet(ws, hdr, data, [18,12,12,40],
 '棉朵BloomBaby · 附件02-5 组织与编制（截至2025-11-01）',
 notes=['口径说明：①编制=全职员工数（时点值）；②Q4外包客服+50人为临时用工不计编制；③编制无季度变动记录，2025-09-30与2025-11-01同口径。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_财务与经营数据底稿.xlsx'))

# 附件03 核验规则
RULES = [
 ['IU-U01','报告期口径','"2025Q3"=2025-07~09单季；"前三季/YTD-9M"=2025-01~09累计；"2025H1"=2025-01~06累计；"2025年"未加限定词=2025-01~10；单季数与累计数不得互换','例：Q3单季US$1,969,100≠前三季US$5,538,287'],
 ['IU-U02','增长率口径','同比=本期÷上年同期-1；环比=本期÷上期-1；分母必须为上年同期/上期同口径数值','例：Q3同比分母=2024Q3，环比分母=2025Q2'],
 ['IU-U03','占比口径','渠道占比=该渠道当期确认收入÷当期全部渠道确认收入合计；分子分母同时段同币种（统一USD）','例：Q3占比分母=Q3六渠道合计US$1,969,100'],
 ['IU-U04','时点vs时段','货币资金/编制/在售SKU为时点值（季末或报告日）；收入/订单/GMV为时段值；时点值不得用相邻时点冒充','例：2025-09-30现金US$5,430,000≠2025-10-31 US$5,610,000'],
 ['IU-U05','容差标准','金额±1%或±US$1,000取大者；百分比±0.5pp；比率±0.1pp；四舍五入到显示精度后判定','超出容差判不通过'],
 ['IU-U06','币种口径','对外材料统一USD；原币表述须按FX折算并注明；EUR→USD=×1.0986、MXN→USD=÷17.32、CNY→USD=÷7.10','附件02原币列+附件03汇率'],
 ['IU-U07','GMV与收入区分','GMV=买家支付总额；确认收入=GMV-退款-平台费用；两者不得同额表述或互相替代','各渠道收入/GMV率见附件02'],
 ['IU-U08','时效口径','Q3报告数据截至2025-09-30；补充披露的"最新"经营数据可更新至2025-10-31但须单独标注时点','基准日2025-11-01'],
 ['IU-U09','数据缺口与上期一致性','附件未提供数据源的主张标记"数据缺口"；与Q2报告披露数对比时，重述差异≤±1%视为一致并须注明','上期披露见附件04'],
 ['IU-U10','更正要求','判定不通过项须给出：更正值、更正依据（附件+位置）、差异说明；通过项仅标注复算值','更正值须可由附件独立复算'],
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则'
hdr = ['规则编号','规则名称','口径','说明']
data = [list(r) for r in RULES]
style_sheet(ws, hdr, data, [10,16,80,36],
 '棉朵BloomBaby · 附件03 2025Q3投资者更新数据核验规则 IU-U01~10',
 notes=['说明：①本规则集适用于Q3投资者更新全部量化主张；②规则优先级：IU-U01/U04口径定义 > IU-U02/U03计算口径 > IU-U05容差判定。'])
wb.save(os.path.join(ATT, '附件03_Q3更新口径与核验规则.xlsx'))

# 附件04 Q2报告披露摘录
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Q2披露摘录'
hdr = ['披露项','Q2报告披露值','口径','备注']
data = [
 ['2025Q2单季确认收入','US$1,845,000','单季','披露时按千位四舍五入'],
 ['2025H1累计确认收入','US$3,570,000','累计','披露时按千位四舍五入'],
 ['2025-06-30货币资金余额','US$5,020,000','时点','季末余额'],
 ['2025Q2订单量','29,700单','时段','披露时按百位取整'],
 ['2025Q2毛利率','45.9%','损益','季度损益口径'],
]
style_sheet(ws, hdr, data, [30,22,10,40],
 '棉朵BloomBaby · 附件04 2025Q2投资者更新披露数摘录（上期一致性核对基准）',
 notes=['口径说明：①本表为Q2报告已向投资人披露的数值，用于IU-U09重述一致性核对；②披露值按千位/百位取整，与底稿精确值的差异在±1%容差内属正常；③Q3报告引用H1等累计指标时须与本表核对。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_2025Q2投资者更新披露摘录.xlsx'))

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
style_sheet(ws, hdr, data, [12,8,10,110],
 '棉朵BloomBaby · 2025Q3投资者更新数据核验结论总览（基准日2025-11-01）',
 notes=['口径：①判定∈{通过/不通过/无法核验}；②占比%分母=全部主张23条；③Q3数据截至2025-09-30，补充披露截至2025-10-31。'], freeze=4)

ws = wb.create_sheet('逐条核验明细')
hdr = ['主张编号','材料位置','指标名称','期间','材料值','复算值','差异说明','判定','依据']
data = []
for c in CLAIMS:
    correct, corr_str, tol, verdict = eval_claim(c)
    if verdict == '通过':
        diff_note = '材料值与复算值一致（容差内）'; basis = '附件02/04'
    elif verdict == '不通过':
        diff_note = CORRECTIONS[c[0]]; basis = '附件02'
    else:
        diff_note = CORRECTIONS[c[0]]; basis = 'IU-U09'
    data.append([c[0], c[1], c[2], c[6], c[3], corr_str, diff_note, verdict, basis])
style_sheet(ws, hdr, data, [10,14,32,16,24,34,60,10,12],
 '棉朵BloomBaby · 逐条核验明细（23条主张）',
 notes=['复算值列为按IU-U01~08口径由附件数据独立计算的结果。'], freeze=4)

ws = wb.create_sheet('更正清单')
hdr = ['主张编号','指标名称','材料值','更正值','更正依据','更正说明']
data = []
for c in CLAIMS:
    if eval_claim(c)[3] != '不通过':
        continue
    correct, corr_str, tol, verdict = eval_claim(c)
    data.append([c[0], c[2], c[3], corr_str, '附件02', CORRECTIONS[c[0]]])
style_sheet(ws, hdr, data, [10,30,24,36,10,70],
 '棉朵BloomBaby · 不通过项更正清单（11条）',
 notes=['更正值均可由附件02底稿独立复算；Q23为数据缺口不列入更正。'], freeze=4)

ws = wb.create_sheet('口径说明')
notes = [
 f'1. 核验基准日{ASOF}；Q3报告期=2025-07~09，补充披露截至2025-10-31；规则依据附件03 IU-U01~10。',
 f'2. 主张总数{n}条：通过{len(pass_ids)}条、不通过{len(fail_ids)}条、无法核验{len(unver_ids)}条（Q23数据缺口）。',
 '3. 关键复算值：Q3单季收入US$1,969,100（环比+6.9%/同比+79.4%）；前三季累计US$5,538,287（净利US$573,766/净利率10.4%）；Q3末现金US$5,430,000、10-31现金US$5,610,000。',
 '4. 口径陷阱：Q13系前三季累计冒充单季、Q14系10-31时点冒充季末、Q16系GMV与收入混同、Q22系MXN数值误标USD——均按IU-U01/U04/U07/U06判不通过。',
 '5. 上期一致性：Q11引用H1收入US$3,569,188与Q2报告披露US$3,570,000差异US$188在±1%容差内，判一致（IU-U09）。',
 '6. 本报告全部数字可由附件01~04独立复算；不通过项更正值见"更正清单"。',
]
for i, t in enumerate(notes, 1):
    ws.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '2025Q3投资者更新数据核验报告.xlsx'))

# ============ derived.json ============
json.dump(dict(
    asof=ASOF, n_claims=n, n_pass=len(pass_ids), n_fail=len(fail_ids), n_unver=len(unver_ids),
    rev_q3=REV_Q3, rev_q2=REV_Q2, rev_q3p=REV_Q3P, qoq=round(QOQ, 2), yoy=round(YOY, 2),
    rev_h1=REV_H1, rev_9m=REV_9M, net_9m=NET_9M, nm_9m=round(NM_9M, 2),
    q3_gm=Q3_PNL['gm'], ord_q3=ORD_Q3, aov_q3=round(AOV_Q3, 2), gmv_q3=GMV_Q3,
    cash_q3=CASH_Q3, cash_oct=CASH_OCT,
    ch_q3_share={k: round(v, 2) for k, v in CH_Q3_SHARE.items()},
    ch_q3_yoy={k: round(v, 1) for k, v in CH_Q3_YOY.items()},
    amz_eu_q3_eur=AMZ_EU_Q3_EUR, ml_q3_mxn=ML_Q3_MXN, ml_q3_usd=round(ML_Q3_USD, 2),
    claims=[dict(id=c[0], metric=c[2], claimed=c[3], correct=eval_claim(c)[1], verdict=eval_claim(c)[3]) for c in CLAIMS],
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

print('claims:', n, 'pass:', len(pass_ids), 'fail:', len(fail_ids), 'unver:', len(unver_ids))
for c in CLAIMS:
    print(c[0], c[2][:16], '|材料值:', c[3], '|复算:', eval_claim(c)[1], '|', eval_claim(c)[3])
