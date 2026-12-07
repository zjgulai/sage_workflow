#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056565636681512 · 资本项目与投资者沟通工作流/编制投资者沟通材料
场景：棉朵BloomBaby 投资者关系团队，2025-11-12，编制《2025年前三季度投资者
沟通材料数据底稿》：核心KPI、分渠道表现、盈利能力、费用现金流、增长战略
支撑、风险指标、Q&A备查，须满足IR-01~08规范并与上期已披露口径一致。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave52_common as W
import openpyxl
from openpyxl.styles import Alignment

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
r2 = W.r2

ASOF = '2025-11-12'
PERIOD = '2025Q1-Q3累计'

# ============ 附件01 分渠道经营数据 ============
# (渠道, 2025营收, 2024营收, 2025订单, 2025GMV, 备注)
CH = [
 ('Amazon US',8420000,6200000,96500,9310000,'第一大渠道'),
 ('Amazon EU（DE/UK）',4860000,2850000,58200,5240000,'欧洲放量'),
 ('Shopify独立站',1980000,1380000,24800,2150000,'复购率22.4%'),
 ('TikTok Shop US/UK',2140000,680000,31400,2380000,'增速最快'),
 ('Mercado Libre墨西哥',760000,407000,9600,840000,'西语市场'),
 ('线下门店及天猫/京东',460000,379000,5300,510000,'北美3店+国内2店+天猫京东'),
]
CH_TOT = dict(rev=18620000, rev24=11496000, gmv=20430000, orders=225800)

# ============ 附件02 损益与费用（季度） ============
# (季度, 营收, 营业成本, 广告费, 履约费, 运营费用, 汇兑损益, 税前利润, 所得税, 净利润)
PL = [
 ('2025Q1',5420000,3230000,780000,542000,271000,12000,609000,152000,457000),
 ('2025Q2',6020000,3570000,890000,602000,301000,-28000,629000,157000,472000),
 ('2025Q3',7180000,4580000,1010000,718000,359000,-76000,437000,120000,317000),
]
# 校验列: 毛利=营收-成本; 税前=毛利-广告-履约-运营+汇兑; 净利=税前-税
for q,rev,cogs,ad,ful,ops,fx,tp,tax,net in PL:
    gp = rev-cogs; pretax = gp-ad-ful-ops+fx
    assert gp-ad-ful-ops+fx == tp, (q,'pretax',gp-ad-ful-ops+fx,tp)
    assert tp-tax == net, (q,'net')

def gp(rev,cogs): return rev-cogs
PL_SUM = [sum(x[i] for x in PL) for i in range(1,10)]
# PL_SUM: rev,cogs,ad,ful,ops,fx,tp,tax,net

# ============ 附件03 投资者材料模板与规范 IR-01~08 ============
RULES = [
 ['IR-01','材料结构','投资者沟通材料数据底稿必须包含八个部分：核心KPI摘要/分渠道表现/盈利能力/费用与现金流/增长战略支撑/风险指标/Q&A数据备查/口径说明','缺部分即不完整'],
 ['IR-02','KPI口径','GMV=买家支付金额；营收=扣退货折扣后确认收入口径；毛利率=（营收-营业成本）/营收；净利率=净利润/营收；广告费率=广告费/营收；ROAS=广告归因GMV/广告费；客单价=营收/订单数；渠道占比=渠道营收/总营收','口径定义详见附件05'],
 ['IR-03','期间与状态标注','所有KPI须标注期间（2025Q1-Q3累计/单季/TTM）与数据状态（未经审计/已审计）；未经审计数据须显式标注','未经审计=内部结账口径'],
 ['IR-04','同比标注','增长率须标注分母为上年同期并给出计算式（本期/上年同期-1）','同比基数=2024年同期'],
 ['IR-05','一致性处理','与附件04上期已披露数据冲突时，以最近一期更正后口径为准并加注说明；已更正错误数据不得再次引用','更正记录见附件04'],
 ['IR-06','汇率口径','境外收入按交易发生日汇率折算USD列报；比较期按可比口径重述；汇率锚点USD/CNY7.10、EUR/CNY7.80、MXN/CNY0.41','金额均为USD'],
 ['IR-07','风险指标','须包含四类风险的量化指标：汇率波动/平台政策/库存与物流/监管合规','指标见附件01/02/04'],
 ['IR-08','免责声明','含预测性内容须附安全港声明；历史业绩不代表未来表现','预测内容单独标注'],
]

# ============ 附件04 上期投资者材料数据 ============
PRIOR = [
 ('2024财年营收（已披露）',15240000,'USD','已审计','2024年报口径'),
 ('2024财年净利润（已披露）',620000,'USD','已审计','净利率4.1%'),
 ('2024财年广告费率（已披露）',15.8,'%','已审计','广告费/营收'),
 ('2024Q1-Q3营收（重述后）',11496000,'USD','已审计','与本期同比基数一致'),
 ('2025Q2 GMV更正记录','原披露$5.62M→更正后$5.39M（下修4.2%）','USD','已更正','2025-09-02更正公告'),
 ('2025H1经营回顾（已披露）','营收$11.42M/净利$929K','USD','已披露','2025-08-15投资者通稿'),
]
# 校验: 2025Q1+Q2营收 = 542+6020=11420K=11.42M ✓; 净利457+472=929K ✓

# ============ 附件05 KPI口径定义表 ============
KPI_DEF = [
 ('GMV','买家支付金额（含税前成交额，不扣退货）','渠道经营报表'),
 ('营收','扣退货、折扣与促销后的确认收入口径','财务部结账'),
 ('毛利','营收-营业成本（采购成本+头程+平台仓储履约分摊）','财务部结账'),
 ('毛利率','毛利/营收×100%','计算值'),
 ('净利润','税前利润-所得税（含海外子公司预提税）','财务部结账'),
 ('净利率','净利润/营收×100%','计算值'),
 ('广告费','Amazon/Google/TikTok广告消耗合计','广告平台导出'),
 ('广告费率','广告费/营收×100%','计算值'),
 ('ROAS','广告归因GMV/广告费（平台归因口径，非全链路）','广告平台导出'),
 ('客单价','营收/订单数（USD）','计算值'),
 ('渠道占比','渠道营收/总营收×100%','计算值'),
 ('存货周转天数','期末存货余额/近90天营业成本×90','ERP库存快照'),
 ('同比增速','（本期-上年同期）/上年同期×100%','计算值'),
]

# ============ 附件落盘 ============
# 附件01 分渠道
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分渠道经营数据'
hdr = ['渠道','2025Q1-Q3营收USD','2024Q1-Q3营收USD','营收同比%','2025订单数','2025GMV USD','备注']
data = [[c[0],c[1],c[2],r2((c[1]/c[2]-1)*100),c[3],c[4],c[5]] for c in CH] + [['合计',CH_TOT['rev'],CH_TOT['rev24'],'62.0',CH_TOT['orders'],CH_TOT['gmv'],'—']]
style_sheet(ws, hdr, data, [22,16,16,10,12,14,26],
 '棉朵BloomBaby · 附件01 分渠道经营数据（2025Q1-Q3累计 vs 2024同期）',
 notes=['口径：营收=扣退货折扣后确认收入口径；GMV=买家支付金额口径；金额USD；同比基数=2024年同期。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_分渠道经营数据汇总.xlsx'))

# 附件02 损益
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '季度损益'
hdr = ['季度','营收USD','营业成本USD','毛利USD','毛利率%','广告费USD','广告费率%','履约费USD','运营费用USD','汇兑损益USD','税前利润USD','所得税USD','净利润USD','净利率%']
data = []
for q,rev,cogs,ad,ful,ops,fx,tp,tax,net in PL:
    g = gp(rev,cogs)
    data.append([q,rev,cogs,g,r2(g/rev*100),ad,r2(ad/rev*100),ful,ops,fx,tp,tax,net,r2(net/rev*100)])
# 合计行
tot = PL_SUM
data.append(['Q1-Q3合计',tot[0],tot[1],tot[0]-tot[1],r2((tot[0]-tot[1])/tot[0]*100),
             tot[2],r2(tot[2]/tot[0]*100),tot[3],tot[4],tot[5],tot[6],tot[7],tot[8],r2(tot[8]/tot[0]*100)])
style_sheet(ws, hdr, data, [12,13,13,12,9,12,10,11,12,12,13,11,12,9],
 '棉朵BloomBaby · 附件02 分季度损益与费用（2025Q1-Q3，未经审计）',
 notes=['口径：毛利=营收-营业成本；毛利率=毛利/营收；净利=税前-所得税；Q3所得税含海外子公司预提税；金额USD。'], freeze=4)

ws = wb.create_sheet('现金流与运营指标')
hdr = ['指标','数值','单位','数据状态/口径']
ops_metrics = [
 ('经营活动现金流净额（2025Q1-Q3）',2350000,'USD','未经审计'),
 ('存货周转天数（2025-09-30）',47,'天','ERP库存快照口径'),
 ('广告归因ROAS（2025Q1-Q3）',3.6,'倍','平台归因口径，非全链路'),
 ('独立站用户复购率（2025Q1-Q3）',22.4,'%','独立站BI'),
 ('汇率锚点 USD/CNY',7.10,'—','2025-10均值'),
 ('汇率锚点 EUR/CNY',7.80,'—','2025-10均值'),
 ('汇率锚点 MXN/CNY',0.41,'—','2025-10均值'),
]
data = [list(m) for m in ops_metrics]
style_sheet(ws, hdr, data, [40,12,10,40],
 '棉朵BloomBaby · 附件02 现金流与运营指标（2025Q1-Q3）', freeze=4)
wb.save(os.path.join(ATT, '附件02_损益与费用数据.xlsx'))

# 附件03 规范
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '材料规范'
hdr = ['规则编号','规则名称','口径','说明']
data = [list(r) for r in RULES]
style_sheet(ws, hdr, data, [10,16,95,40],
 '棉朵BloomBaby · 附件03 投资者沟通材料模板与规范 IR-01~08',
 notes=['说明：①本规范适用于投资者通稿、路演材料、业绩说明等对外投资者沟通材料的数据底稿；②KPI口径定义见附件05；③上期已披露数据见附件04。'])
wb.save(os.path.join(ATT, '附件03_投资者材料模板与规范.xlsx'))

# 附件04 上期数据
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '上期已披露数据'
hdr = ['项目','数值','单位','数据状态','备注']
data = [list(p) for p in PRIOR]
style_sheet(ws, hdr, data, [34,40,8,10,40],
 '棉朵BloomBaby · 附件04 上期投资者材料已披露数据与更正记录',
 notes=['口径说明：①本表为上期已对外披露口径，冲突时以最近一期更正后口径为准（IR-05）；②2025Q2 GMV已按2025-09-02更正公告下修4.2%，引用须用更正后$5.39M；③同比基数=2024Q1-Q3营收$11,496,000。'], freeze=4)

# 附件04-C 战略与合规事项（投资者材料引用口径；IR-07四类风险指标的合规/战略出处）
ws2 = wb.create_sheet('战略与合规事项')
hdr2 = ['类别','事项','关键事实/日期','数据状态','备注']
data2 = [
 ['增长战略','东南亚市场进入','首站泰国；2025-10公司战略公告已公告计划','已公告','资本开支为内部测算口径，不对外披露金额'],
 ['监管合规','二类医疗器械备案','备案有效期至2027-03-31','在有效期内','产品注册状态正常'],
 ['监管合规','ISO 9001质量管理体系认证','2025-06获证','有效','年度监督审核正常'],
 ['监管合规','墨西哥VAT自查','2025-10完成','已完成','Mercado Libre墨西哥站合规自查'],
]
style_sheet(ws2, hdr2, data2, [12,24,42,12,36],
 '棉朵BloomBaby · 附件04-C 战略与合规事项（投资者材料引用口径）',
 notes=['口径说明：①本表为对外投资者材料可引用的战略与合规事实，须与附件01/02经营数据配合使用；②事项状态以本表登记为准。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_上期投资者材料数据.xlsx'))

# 附件05 KPI口径
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'KPI口径定义'
hdr = ['指标','定义','数据来源']
data = [list(k) for k in KPI_DEF]
style_sheet(ws, hdr, data, [16,90,20],
 '棉朵BloomBaby · 附件05 KPI口径定义表', freeze=4)
wb.save(os.path.join(ATT, '附件05_KPI口径定义表.xlsx'))

# ============ 计算 ============
REV = PL_SUM[0]; COGS = PL_SUM[1]; GP_TOT = REV-COGS
AD = PL_SUM[2]; FUL = PL_SUM[3]; OPS = PL_SUM[4]; FX = PL_SUM[5]
TP = PL_SUM[6]; TAX = PL_SUM[7]; NET = PL_SUM[8]
Yoy = r2((REV/CH_TOT['rev24']-1)*100)
CH_ROWS = []
for c in CH:
    aov = r2(c[1]/c[3])
    share = r2(c[1]/REV*100)
    yoy_c = r2((c[1]/c[2]-1)*100)
    CH_ROWS.append([c[0],c[1],c[2],yoy_c,c[3],c[4],share,aov])
AOV_TOT = r2(REV/CH_TOT['orders'])
GMV_AOV = r2(CH_TOT['gmv']/CH_TOT['orders'])

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '核心KPI摘要'
hdr = ['指标','本期值（2025Q1-Q3累计）','上年同期','同比%','口径','数据状态']
kpis = [
 ['营收（USD）',REV,CH_TOT['rev24'],Yoy,'扣退货折扣后确认收入口径','未经审计'],
 ['GMV（USD）',CH_TOT['gmv'],None,'—','买家支付金额口径','未经审计'],
 ['订单数（单）',CH_TOT['orders'],None,'—','全渠道合计','未经审计'],
 ['毛利（USD）',GP_TOT,None,'—','营收-营业成本','未经审计'],
 ['毛利率%',r2(GP_TOT/REV*100),None,'—','毛利/营收','计算值'],
 ['净利润（USD）',NET,None,'—','税前-所得税；2025H1已披露净利$929,000可作中期对照','未经审计'],
 ['净利率%',r2(NET/REV*100),None,'—','净利润/营收','计算值'],
 ['客单价（USD/单）',AOV_TOT,None,'—','营收/订单数','计算值'],
 ['广告费（USD）',AD,None,'—','三平台合计','未经审计'],
 ['广告费率%',r2(AD/REV*100),None,'—','广告费/营收；2024财年披露值15.8%（年度口径不作同期对照）','计算值'],
 ['ROAS（倍）',3.6,None,'—','广告归因GMV/广告费','平台归因口径'],
 ['存货周转天数（天）',47,None,'—','期末存货/近90天营业成本×90','ERP口径'],
]
data = [[k[0],k[1],k[2] if k[2] is not None else '—',k[3] if k[3] is not None else '—',k[4],k[5]] for k in kpis]
style_sheet(ws, hdr, data, [22,20,14,10,44,12],
 '棉朵BloomBaby · 2025年前三季度核心KPI摘要（IR-01/02/03）',
 notes=['期间=2025Q1-Q3累计；同比基数=2024年同期；金额USD；未经审计数据已标注。'], freeze=4)

ws = wb.create_sheet('分渠道表现')
hdr = ['渠道','2025营收USD','2024营收USD','营收同比%','2025订单数','2025GMV USD','营收占比%','客单价USD']
style_sheet(ws, hdr, CH_ROWS + [['合计',REV,CH_TOT['rev24'],Yoy,CH_TOT['orders'],CH_TOT['gmv'],100.0,AOV_TOT]],
 [22,14,14,11,12,14,11,12],
 '棉朵BloomBaby · 分渠道经营表现（2025Q1-Q3）',
 notes=['营收占比=渠道营收/总营收$18,620,000；客单价=营收/订单数；GMV=买家支付金额口径。'], freeze=4)

ws = wb.create_sheet('盈利能力')
hdr = ['季度','营收USD','毛利USD','毛利率%','净利润USD','净利率%','环比说明']
data = []
for i,(q,rev,cogs,ad,ful,ops,fx,tp,tax,net) in enumerate(PL):
    g = gp(rev,cogs)
    note = {0:'基数期',1:'毛利率维持40%+，净利率7.8%',2:'毛利率降至36.2%（大件占比+夏季折扣），汇兑损失$76K拖累，净利率4.4%'}[i]
    data.append([q,rev,g,r2(g/rev*100),net,r2(net/rev*100),note])
data.append(['Q1-Q3合计',REV,GP_TOT,r2(GP_TOT/REV*100),NET,r2(NET/REV*100),'累计毛利率38.9%/净利率6.7%'])
style_sheet(ws, hdr, data, [12,13,12,10,12,10,56],
 '棉朵BloomBaby · 盈利能力趋势（季度）',
 notes=['毛利=营收-营业成本；净利率=净利润/营收；Q3毛利率下降主因大件占比提升与夏季促销折扣。'], freeze=4)

ws = wb.create_sheet('费用与现金流')
hdr = ['项目','Q1','Q2','Q3','Q1-Q3合计','占营收%','口径说明']
rows_f = [
 ['广告费USD',PL[0][3],PL[1][3],PL[2][3],AD,r2(AD/REV*100),'三平台合计，广告费率14.4%'],
 ['履约费USD',PL[0][4],PL[1][4],PL[2][4],FUL,r2(FUL/REV*100),'平台仓储履约+头程分摊，约10.0%'],
 ['运营费用USD',PL[0][5],PL[1][5],PL[2][5],OPS,r2(OPS/REV*100),'人力/办公/差旅等，约5.0%'],
 ['汇兑损益USD',PL[0][6],PL[1][6],PL[2][6],FX,'—','Q3损失$76K为主因（EUR/MXN波动）'],
 ['所得税USD',PL[0][8],PL[1][8],PL[2][8],TAX,r2(TAX/TP*100),'Q3含海外子公司预提税'],
 ['净利润USD',PL[0][9],PL[1][9],PL[2][9],NET,r2(NET/REV*100),'净利率6.7%'],
]
for r in rows_f: data2 = list(r)
style_sheet(ws, hdr, rows_f, [18,12,12,12,14,10,52],
 '棉朵BloomBaby · 费用与现金流（2025Q1-Q3）',
 notes=['占营收%=合计/总营收$18,620,000；经营活动现金流Q1-Q3净额$2,350,000（财务部，未经审计）。'], freeze=4)

ws = wb.create_sheet('增长战略与风险指标')
hdr = ['类别','事项','量化指标','数据来源','备注']
data = [
 ['增长战略','东南亚市场进入（首站泰国）','FY2026资本开支计划内（内部测算，不对外披露金额）','附件04','已公告计划'],
 ['增长战略','TikTok Shop US/UK扩张','营收$2.14M/YoY+214.7%/占比11.5%','附件01','增速最快渠道'],
 ['增长战略','欧洲站放量','Amazon EU营收$4.86M/YoY+70.5%/占比26.1%','附件01','第二大渠道'],
 ['增长战略','独立站复购','复购率22.4%/营收$1.98M/YoY+43.5%','附件01/04','高复购自有渠道'],
 ['风险-汇率','汇率波动','Q3汇兑损失$76K；锚点USD/CNY7.10/EUR/CNY7.80/MXN/CNY0.41','附件02/04','EUR/MXN波动为主因'],
 ['风险-平台政策','平台佣金与广告成本','广告费率14.4%/ROAS 3.6','附件02','广告成本占比高位'],
 ['风险-库存物流','库存周转','存货周转天数47天（2025-09-30）','附件04','ERP口径'],
 ['风险-合规','产品注册与体系认证','二类备案有效期至2027-03-31；ISO9001获证2025-06；墨西哥VAT自查2025-10完成','附件04','无重大合规事项'],
]
style_sheet(ws, hdr, data, [14,30,52,14,30],
 '棉朵BloomBaby · 增长战略支撑与四类风险指标（IR-07）', freeze=4)

ws = wb.create_sheet('Q&A数据备查')
hdr = ['预期问题','数据回答','依据']
data = [
 ['Q3毛利率为何降至36.2%？','大件占比提升+夏季促销折扣；Q3毛利率36.2% vs Q1 40.4%/Q2 40.7%；累计38.9%','附件02'],
 ['TikTok Shop增长是否可持续？','营收$2.14M/YoY+214.7%/订单31,400/客单价$68.15；占比11.5%仍小','附件01'],
 ['净利率下滑原因？','Q3净利率4.4%：毛利率下降+汇兑损失$76K；Q1-Q3累计6.7%','附件02'],
 ['现金流状况？','经营活动现金流净额$2.35M（Q1-Q3）','附件02口径说明'],
 ['2024年数据是否可比？','同比基数=2024Q1-Q3营收$11,496,000（重述后已审计口径）；2025Q2 GMV已按更正公告下修4.2%','附件04'],
 ['全年展望？','Q4为双11/黑五/圣诞大促期，备货与广告计划已排定；预测性内容须附安全港声明','IR-08'],
]
style_sheet(ws, hdr, data, [30,80,14], '棉朵BloomBaby · 投资者Q&A数据备查', freeze=4)

ws = wb.create_sheet('口径说明')
notes = [
 f'1. 报告期间=2025Q1-Q3累计（{PERIOD}）；同比基数=2024年同期，营收$11,496,000→本期$18,620,000，同比+{Yoy}%。',
 '2. 核心KPI：营收$18,620,000（+62.0%）、GMV$20,430,000、订单225,800、毛利$7,240,000（毛利率38.9%）、净利$1,246,000（净利率6.7%）、客单价$82.46、广告费率14.4%、ROAS 3.6、存货周转47天。',
 '3. 分渠道：Amazon US占比45.2%（YoY+35.8%）、Amazon EU 26.1%（+70.5%）、TikTok Shop 11.5%（+214.7%）、Shopify 10.6%（+43.5%）、Mercado Libre 4.1%（+86.7%）、线下及天猫京东2.5%（+21.4%）。',
 '4. 一致性处理：2025Q2 GMV按2025-09-02更正公告采用更正后口径（下修4.2%），原披露值不再引用；上期已披露数据以附件04为准。',
 '5. 数据状态：本底稿全部经营数据为未经审计内部结账口径，对外引用前须由财务总监确认；金额均为USD（IR-06汇率口径）。',
 '6. 增长战略中的资本开支金额为内部测算口径，不写入对外材料；预测性表述须附安全港声明（IR-08）。',
]
for i,n in enumerate(notes,1):
    ws.cell(i,1,n).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '2025年前三季度投资者沟通材料数据底稿.xlsx'))

# ============ derived.json ============
json.dump(dict(
    asof=ASOF, period=PERIOD,
    rev=REV, rev24=CH_TOT['rev24'], yoy=Yoy, gmv=CH_TOT['gmv'], orders=CH_TOT['orders'],
    cogs=COGS, gp=GP_TOT, gp_rate=r2(GP_TOT/REV*100),
    ad=AD, ad_rate=r2(AD/REV*100), ful=FUL, ops=OPS, fx=FX, tp=TP, tax=TAX, net=NET,
    net_rate=r2(NET/REV*100), aov=AOV_TOT, gmv_aov=GMV_AOV,
    quarters=[dict(q=p[0],rev=p[1],cogs=p[2],gp=p[1]-p[2],gp_rate=r2((p[1]-p[2])/p[1]*100),
                   ad=p[3],ad_rate=r2(p[3]/p[1]*100),ful=p[4],ops=p[5],fx=p[6],
                   tp=p[1]-p[2]-p[3]-p[4]-p[5]+p[6],tax=p[8],net=p[9],net_rate=r2(p[9]/p[1]*100)) for p in PL],
    channels=[dict(name=c[0],rev25=c[1],rev24=c[2],yoy=r2((c[1]/c[2]-1)*100),orders=c[3],gmv=c[4],share=r2(c[1]/REV*100),aov=r2(c[1]/c[3])) for c in CH]),
    open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)

print('REV',REV,'Yoy',Yoy,'GP',GP_TOT,r2(GP_TOT/REV*100),'NET',NET,r2(NET/REV*100))
print('AD',AD,r2(AD/REV*100),'AOV',AOV_TOT)
for c in CH_ROWS: print(c)
for q in PL: print(q[0],'gp%',r2((q[1]-q[2])/q[1]*100),'net%',r2(q[9]/q[1]*100))
