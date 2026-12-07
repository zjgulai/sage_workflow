#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056908905926440 · 公司战略与年度规划工作流/制定公司战略选项
场景：2025-11-01 管理层要求战略与规划部在2026年度规划前提交公司级
战略选项（2026-2028三年期），围绕增长引擎选择，输出《2026-2028公司战略选项方案》。

生成 attachments(5份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave76_common as W
import openpyxl
from openpyxl.styles import Alignment

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
r2 = W.r2
ASOF, CUTOFF = W.ASOF, W.DATA_CUTOFF

# ============ 选项测算参数（战略与规划部预研口径，USD M） ============
# 中期经营推演（附件01给出，供选项测算基数）
REV_PATH = {2026: 12.0, 2027: 15.0, 2028: 18.0}          # USD M
PLAT_SHARE = {2026: 0.52, 2027: 0.50, 2028: 0.48}         # Amazon系收入占比假设
ELIG_SHARE = 0.62                                          # 消耗品+喂养+洗护=62%
COGS_BASE, COGS_TARGET = 0.54, 0.50                        # 供应链选项COGS率
PL_CONV, PL_PREM = 0.30, 0.08                              # 私有品牌转化SKU占比/ASP溢价
MIG_SCEN = {'保守': 0.15, '基准': 0.25, '乐观': 0.35}        # 平台收入迁移比例(2028)
FEE_DIFF = 0.14                                            # DTC vs Amazon收入/GMV率差(GMV口径)
NEWCUST_UPLIFT = 0.08                                      # 迁移客户新客收入贡献率
REV_RATE_AMZ, REV_RATE_DTC = 0.795, 0.94                   # 加权平台/DTC收入GMV率

# 可及市场（USD M）：东南亚=TH+VN+ID；高端细分=北美+欧洲高端价格带
SEA_MKT = {2025: 2845, 2026: 3100, 2027: 4000, 2028: 5000}
PRE_MKT = {2026: 1900, 2027: 2150, 2028: 2400}
SEA_SOM = {'保守': 0.0008, '基准': 0.0015, '乐观': 0.0025}
PRE_SOM = {'保守': 0.0008, '基准': 0.0015, '乐观': 0.0030}

# 投入测算（USD，分年）
INV = {
 'A': {2026: 2_800_000, 2027: 1_500_000, 2028: 1_000_000},
 'B': {2026: 1_200_000, 2027: 1_500_000, 2028: 1_300_000},
 'C': {2026: 1_000_000, 2027: 1_200_000, 2028: 800_000},
 'D': {2026: 900_000, 2027: 1_100_000, 2028: 900_000},
}
ANNUAL_ENV = 4_200_000

# ============ 收入/价值测算 ============
def opt_rev(opt, scen, year):
    """A/B: 可及市场×SOM；单位USD M"""
    if opt == 'A':
        return SEA_MKT[year] * SEA_SOM[scen]
    if opt == 'B':
        return PRE_MKT[year] * PRE_SOM[scen]
    return None

def opt_c_profit(year, mig):
    """C渠道重构：2028迁移比例mig线性爬坡(2026=40%,2027=70%,2028=100%)，
    年增量利润=迁移GMV×费率差+迁移收入×新客贡献率；单位USD M"""
    ramp = {2026: 0.4, 2027: 0.7, 2028: 1.0}[year]
    plat_rev = REV_PATH[year] * PLAT_SHARE[year]
    mig_rev = plat_rev * mig * ramp
    mig_gmv = mig_rev / REV_RATE_AMZ
    fee_uplift = mig_gmv * FEE_DIFF
    newcust = mig_rev * NEWCUST_UPLIFT
    return fee_uplift + newcust

def opt_d_profit(year):
    """D供应链一体化：COGS节约+私有品牌溢价收入×增量毛利贡献；单位USD M"""
    elig = REV_PATH[year] * ELIG_SHARE
    cogs_save = elig * (COGS_BASE - COGS_TARGET)
    pl_rev = elig * PL_CONV * PL_PREM
    pl_profit = pl_rev * (1 - COGS_TARGET)
    return cogs_save + pl_profit

YEARS = [2026, 2027, 2028]
SCENS = ['保守', '基准', '乐观']

# ============ 附件01 公司经营与财务基线 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '核心财务'
hdr = ['指标', 'FY2024', 'FY2025E', '2026E', '2027E', '2028E', '口径/说明']
data = [
 ['确认收入(USD M)', round(W.REV_FY24 / 1e6, 2), round(W.REV_FY25E / 1e6, 2),
  REV_PATH[2026], REV_PATH[2027], REV_PATH[2028], 'FY25E=2025-01~10实际+11/12估算；2026=董事会目标12.0M；2027/2028为中期经营推演'],
 ['毛利率%', 45.0, round(W.FY25E_GM, 1), 47.0, 48.0, 49.0, 'FY25E实际45.8%；2026起目标逐年提升'],
 ['净利率%', 9.77, round(W.FY25E_NM, 1), 11.0, 11.5, 12.0, 'FY25E实际10.4%'],
 ['净利润(USD M)', round(sum(p['net'] for p in W.W73.PNL[:4]) / 1e6, 2),
  round(W.FY25E_NET / 1e6, 2), 1.32, 1.73, 2.16, '2026E=12.0M×11%'],
 ['确认收入同比%', '—', round(W.REV_FY25E_YOY, 1), round((REV_PATH[2026] / (W.REV_FY25E / 1e6) - 1) * 100, 1),
  round((REV_PATH[2027] / REV_PATH[2026] - 1) * 100, 1), round((REV_PATH[2028] / REV_PATH[2027] - 1) * 100, 1),
  'FY25E vs FY24=+79.4%；2026-28推演增速25%/20%'],
]
style_sheet(ws, hdr, data, [18, 12, 12, 10, 10, 10, 60],
 '棉朵BloomBaby · 附件01-1 核心财务基线与中期推演（USD M）',
 notes=['口径说明：①金额单位USD M（百万）；②FY2025E为2025-01~10实际+11/12模型估算；③2027/2028为战略与规划部中期经营推演，非承诺；④净利润=收入×净利率。'], freeze=4)

ws = wb.create_sheet('渠道与品类结构')
hdr = ['维度', '项目', 'FY2025E占比%', '说明']
data = []
for ch in W.W73.CH_ORDER:
    data.append(['渠道', W.W73.CHANNELS[ch]['name'], W.CH_FY25E_SHARE[ch],
                 f"FY2025E收入USD {W.CH_FY25E[ch]:,.0f}"])
data.append(['渠道', 'Amazon系合计(AMZ-US+AMZ-EU)', round(W.CH_FY25E_SHARE['AMZ-US'] + W.CH_FY25E_SHARE['AMZ-EU'], 2),
             '平台依赖度核心指标'])
for cat, share in W.CAT_REV_SHARE.items():
    data.append(['品类', cat, share, '商品中心管理口径'])
style_sheet(ws, hdr, data, [8, 34, 14, 40],
 '棉朵BloomBaby · 附件01-2 FY2025E渠道与品类收入结构',
 notes=['口径说明：①渠道占比分母=六渠道确认收入合计US$8,110,549；②品类占比合计100%；③Amazon系=AMZ-US+AMZ-EU合计占比。'], freeze=4)

ws = wb.create_sheet('组织与资金')
hdr = ['项目', '数值', '说明']
data = [
 ['全职编制(人)', W.W73.HEADCOUNT_FTE, '2025-11-01；2026年末计划140人（净增20）'],
 ['2025-10-31货币资金(USD)', W.W73.CASH_2025_10_31, '银行存款+第三方支付备付金'],
 ['B轮融资(USD)', W.W73.SERIES_B['amount_usd'], '2026Q1计划交割；投后估值US$180M'],
 ['B轮资金用途', '供应链40%/产品30%/市场20%/储备10%', '战略储备金US$3M'],
 ['2026战略专项预算(USD)', ANNUAL_ENV, '董事会2025-10-28决议；年度上限'],
 ['在售SKU数', W.W73.SKU_TOTAL, '成长期9/成熟期14/季节性4'],
]
style_sheet(ws, hdr, data, [30, 30, 60],
 '棉朵BloomBaby · 附件01-3 组织编制与资金状况',
 notes=['口径说明：①B轮尚未交割，2026Q1前战略投入以自有现金安排；②战略专项预算为年度上限，三年期选项分年投入不得突破当年上限。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_公司经营与财务基线.xlsx'))

# ============ 附件02 市场机会矩阵 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '可及市场规模'
hdr = ['目标市场', '口径', '2025', '2026E', '2027E', '2028E', '备注']
data = [
 ['东南亚线上可及（泰国+越南+印尼）', '母婴用品线上可及市场，USD M', SEA_MKT[2025], SEA_MKT[2026], SEA_MKT[2027], SEA_MKT[2028],
  '泰国+越南2025=2,845M（品类口径）；印尼自2027纳入；2026Q2泰国+越南首发'],
 ['北美+欧洲高端母婴细分', '高端价格带（上三分位）线上可及市场，USD M', '—', PRE_MKT[2026], PRE_MKT[2027], PRE_MKT[2028],
  '由商品中心与第三方数据交叉估算的高端细分规模'],
 ['北美线上可及（参照）', '母婴用品线上可及市场，USD B', 34.0, '—', '—', 42.6, '区域总市场口径，仅参照'],
 ['欧洲线上可及（参照）', '母婴用品线上可及市场，USD B', 30.5, '—', '—', 36.9, '同上'],
 ['拉美线上可及（参照）', '母婴用品线上可及市场，USD B', 8.5, '—', '—', 11.9, '同上'],
]
style_sheet(ws, hdr, data, [34, 40, 10, 10, 10, 10, 50],
 '棉朵BloomBaby · 附件02-1 战略选项目标可及市场（USD M，2025-2028E）',
 notes=['口径说明：①东南亚可及市场=泰国+越南（2025-2026）+印尼（2027起）母婴用品线上可及规模；②高端细分=北美+欧洲线上可及市场中高端价格带部分；③参照行单位USD B仅作区域背景，不参与选项测算；④2027/2028为预测值。'], freeze=4)

ws = wb.create_sheet('SOM情景参数')
hdr = ['目标市场', 'SOM保守%', 'SOM基准%', 'SOM乐观%', '测算说明']
data = [
 ['东南亚（A类深耕）', SEA_SOM['保守'] * 100, SEA_SOM['基准'] * 100, SEA_SOM['乐观'] * 100,
  '占可及市场份额；深耕型选项适用；基于跨境母婴白牌/品牌卖家可达份额区间'],
 ['北美+欧洲高端细分（B类深耕）', PRE_SOM['保守'] * 100, PRE_SOM['基准'] * 100, PRE_SOM['乐观'] * 100,
  '占高端细分可及市场份额；高端化选项适用；品牌溢价定位下可达区间'],
]
style_sheet(ws, hdr, data, [34, 14, 14, 14, 60],
 '棉朵BloomBaby · 附件02-2 目标市场份额（SOM）情景参数',
 notes=['口径说明：①SOM=目标市场可及规模中我司可实现份额；②三档情景须同时测算；③份额为2026-2028逐年应用的稳态假设，首年实际达成率通常低于稳态（见OPT-07情景纪律）。'], freeze=4)

ws = wb.create_sheet('渠道迁移参数')
hdr = ['参数', '数值', '口径/来源']
data = [
 ['独立站DTC收入/GMV率', REV_RATE_DTC, '确认收入=GMV×该率（渠道费率表）'],
 ['Amazon系加权收入/GMV率', REV_RATE_AMZ, 'AMZ-US 0.80/AMZ-EU 0.79加权'],
 ['TikTok Shop收入/GMV率', 0.83, '渠道费率表'],
 ['费率差(DTC-Amazon,GMV口径)', FEE_DIFF, '0.94-0.795≈0.14，迁移至DTC每GMV美元多留存14pp'],
 ['2028年平台收入迁移比例-保守', MIG_SCEN['保守'] * 100, '占Amazon系收入比例'],
 ['2028年平台收入迁移比例-基准', MIG_SCEN['基准'] * 100, '同上'],
 ['2028年平台收入迁移比例-乐观', MIG_SCEN['乐观'] * 100, '同上'],
 ['迁移爬坡假设', '2026=40%、2027=70%、2028=100%达目标比例', '线性爬坡至2028稳态'],
 ['迁移客户新客收入贡献率', NEWCUST_UPLIFT, '迁移客户次年复购带来的收入增量/迁移收入'],
 ['Amazon系收入占比路径', '2026=52%、2027=50%、2028=48%', '中期经营推演假设'],
]
style_sheet(ws, hdr, data, [40, 24, 60],
 '棉朵BloomBaby · 附件02-3 渠道迁移测算参数（C类选项）',
 notes=['口径说明：①收入/GMV率用于GMV↔收入换算；②迁移增量利润=迁移GMV×费率差+迁移收入×新客贡献率；③占比路径为推演假设非承诺。'], freeze=4)

ws = wb.create_sheet('供应链升级参数')
hdr = ['参数', '数值', '口径/来源']
data = [
 ['适用品类收入占比', ELIG_SHARE * 100, '消耗品38%+喂养15%+洗护9%=62%（附件01品类结构）'],
 ['COGS率-现状', COGS_BASE * 100, 'FY2025E口径约54%（成本占收入比）'],
 ['COGS率-目标', COGS_TARGET * 100, 'ODM规模效应+私有品牌降本目标'],
 ['私有品牌转化SKU占比', PL_CONV * 100, '适用品类内转化私有品牌的SKU收入占比目标'],
 ['私有品牌ASP溢价', PL_PREM * 100, '私有品牌相对白牌/品牌款的零售价提升'],
 ['增量利润口径', 'COGS节约+私有品牌溢价收入×(1-目标COGS率)', 'D类选项价值测算公式'],
]
style_sheet(ws, hdr, data, [36, 16, 60],
 '棉朵BloomBaby · 附件02-4 供应链纵向一体化测算参数（D类选项）',
 notes=['口径说明：①COGS率=成本占确认收入口径比率；②适用品类占比合计62%；③私有品牌溢价收入的增量利润按目标COGS率折算。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_市场机会矩阵.xlsx'))

# ============ 附件03 竞争格局与对标 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '竞争对标'
hdr = ['对标对象', '来源', '规模/GMV(USD M)', '核心品类', '渠道布局', '对我司威胁/启示']
data = []
for c in W.COMPETITORS:
    data.append([c['name'], c['origin'], c['scale_gmv'], c['note'].split('；')[0] if '；' in c['note'] else c['note'][:30],
                 '跨境电商多渠道', c['note']])
data.append(['棉朵BloomBaby（我司）', '中国', round(W.REV_FY25E / 1e6, 2), '0-6岁全品类27SKU',
             'Amazon US/EU+独立站+TikTok+ML+天猫/京东', 'FY2025E收入US$8.11M；规模处于追赶者位置'])
style_sheet(ws, hdr, data, [30, 8, 18, 30, 34, 56],
 '棉朵BloomBaby · 附件03 跨境母婴竞争格局对标（2025-11口径）',
 notes=['口径说明：①对标GMV为各机构估算口径，仅用于量级参照；②我司规模为FY2025E确认收入口径；③威胁/启示为定性判断列，供选项风险评估引用。'], freeze=4)
wb.save(os.path.join(ATT, '附件03_竞争格局与对标.xlsx'))

# ============ 附件04 资源约束与能力清单 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '资金约束'
hdr = ['约束项', '数值', '说明']
data = [
 ['2026年度战略专项预算上限(USD)', ANNUAL_ENV, '董事会决议；分年投入不得突破'],
 ['三年战略投入测算上限(USD)', ANNUAL_ENV * 3, '2026-2028合计12,600,000（各年上限独立）'],
 ['2025-10-31货币资金(USD)', W.W73.CASH_2025_10_31, 'B轮交割前自有现金'],
 ['B轮融资(USD)', W.W73.SERIES_B['amount_usd'], '2026Q1交割；用途四类见附件01'],
 ['单项举措审批阈值(USD)', 500_000, '>500k须董事会批准'],
]
style_sheet(ws, hdr, data, [36, 22, 60],
 '棉朵BloomBaby · 附件04-1 资金与预算约束',
 notes=['口径说明：①战略专项预算为年度上限，选项分年投入须逐年核对；②B轮资金按既定用途拆分，战略选项新增投入须在年度专项预算内安排或另行申请。'], freeze=4)

ws = wb.create_sheet('团队与供应链')
hdr = ['能力项', '现状', '缺口/约束', '对选项影响']
data = [
 ['全职编制', '120人（商品18/供应链26/品牌营销22/海外运营34/财务法务12/总部8）', '2026年末计划140人，净增20', '东南亚团队6人已列入编制计划'],
 ['东南亚团队', '筹备中6人（泰国2/越南2/供应链1/本地化1）', '2026Q2上线配套', 'A类选项人力已锁定'],
 ['在售SKU', '27个（成长期9/成熟期14/季节性4）', '新品管线12个SKU立项（G5）', '品类扩张依赖研发管线'],
 ['东南亚适配SKU', '可直接售9个/需新增认证备案13个', '认证周期>6个月品类顺延', 'A类首批品类已规避高门槛品类'],
 ['供应链交期', '海运+清关到仓30-52天（品类差异）', '东南亚仓Q3评估建仓', '大件出行交期最长52天'],
 ['供应链评级', '消耗品/喂养/洗护=A级；出行/健康=B级；服饰/配件=C级', 'C级品类需整改', 'D类选项供应链升级对象为A级品类为主'],
]
style_sheet(ws, hdr, data, [18, 50, 40, 44],
 '棉朵BloomBaby · 附件04-2 团队、SKU与供应链能力',
 notes=['口径说明：①SKU适配数据沿用东南亚品类进入评估口径；②供应链评级为采购部季度评估；③能力缺口直接影响选项可行性评分。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_资源约束与能力清单.xlsx'))

# ============ 附件05 战略选项制定规范 ============
RULES = [
 ['OPT-01', '选项数量与增长逻辑',
  '须提交≥3个战略选项，且覆盖≥2种不同增长逻辑：地域扩张/品类延伸/渠道模式重构/供应链与商业模式升级；选项之间应互斥或可组合，须说明组合关系',
  '覆盖要求'],
 ['OPT-02', '选项八要素',
  '每个选项必须完整包含：①战略意图 ②目标市场 ③核心路径 ④资源需求（分年）⑤关键里程碑 ⑥关键假设 ⑦主要风险 ⑧退出/调整条件；缺一不可',
  '结构要求'],
 ['OPT-03', '投入约束',
  '分年投入≤当年战略专项预算US$4,200,000；三年累计投入≤US$12,600,000；单项>US$500,000须标注董事会审批；超出年度上限的选项须注明需B轮专项或追加预算申请',
  '预算红线'],
 ['OPT-04', '收入测算方法',
  '地域/品类类选项：年收入=目标可及市场×SOM，SOM取保守/基准/乐观三档（参数见附件02）；渠道迁移类选项：按迁移GMV×费率差+迁移收入×新客贡献率测算增量利润；供应链类选项：按COGS节约+私有品牌溢价×增量毛利测算增量利润；公式须写明',
  '测算纪律'],
 ['OPT-05', '风险与合规',
  '每个选项≥3条主要风险及对应缓解措施；进入合规门槛=高的市场（东南亚出行/健康品类）须列明认证路径与周期，认证周期>6个月的品类不得计入首年收入',
  '风险要求'],
 ['OPT-06', '评分框架',
  '五维加权评分：市场空间25%+资源匹配25%+风险可控20%+协同效应15%+时间窗口15%；各维1-5分（5=最优），加权总分=Σ(维度分×权重)；每个维度得分须注明数据依据',
  '比选方法'],
 ['OPT-07', '情景纪律',
  '每个选项须给保守/基准/乐观三情景；基准情景为决策依据，乐观情景不得作为唯一依据；首年收入达成率通常低于稳态SOM，须在关键假设中说明',
  '情景要求'],
 ['OPT-08', '交付结构',
  '输出《2026-2028公司战略选项方案》：含选项总览（八要素）、分年投入测算、分年收入/价值测算（三情景）、五维评分矩阵与加权总分、风险与假设清单、推荐组合与首年行动清单',
  '报告结构'],
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '选项制定规范'
hdr = ['规则编号', '规则名称', '规则内容', '类别']
data = [list(r) for r in RULES]
style_sheet(ws, hdr, data, [10, 18, 110, 14],
 '棉朵BloomBaby · 附件05 战略选项制定规范 OPT-01~08（战略委员会2025-10-30发布）',
 notes=['说明：①本规范适用于2026-2028公司级战略选项制定；②规则优先级：OPT-03预算红线>OPT-04测算纪律>OPT-02结构要求>OPT-05风险要求>OPT-06评分>OPT-07情景>OPT-01覆盖>OPT-08交付。'], freeze=4)
wb.save(os.path.join(ATT, '附件05_战略选项制定规范.xlsx'))

# ============ deliverable ============
# 预计算
revA = {y: {s: opt_rev('A', s, y) for s in SCENS} for y in YEARS}
revB = {y: {s: opt_rev('B', s, y) for s in SCENS} for y in YEARS}
profC = {y: {s: opt_c_profit(y, MIG_SCEN[s]) for s in SCENS} for y in YEARS}
profD = {y: {'稳态': opt_d_profit(y)} for y in YEARS}
cumA = {s: sum(revA[y][s] for y in YEARS) for s in SCENS}
cumB = {s: sum(revB[y][s] for y in YEARS) for s in SCENS}
cumC = {s: sum(profC[y][s] for y in YEARS) for s in SCENS}
cumD = sum(profD[y]['稳态'] for y in YEARS)
inv_tot = {k: sum(v.values()) for k, v in INV.items()}

wb = openpyxl.Workbook()
ws = wb.active; ws.title = '选项总览'
hdr = ['选项', '名称', '增长逻辑', '战略意图', '三年累计投入(USD)', '2028E收入/价值(基准)', '加权总分', '排序']
data = [
 ['A', '双海主航道·东南亚深耕', '地域扩张',
  '将2026确立的东南亚方向升级为三年主航道：泰国+越南2026Q2首发，印尼2027跟进，品类从首批2类扩至5类',
  inv_tot['A'], '收入US$7.50M(基准)', '4.20', 1],
 ['B', '高端化跃迁·核心市场升级', '品类/高端化延伸',
  '在北美+欧洲成熟市场推进高端化与品类延伸，提升ASP与毛利，巩固基本盘',
  inv_tot['B'], '收入US$3.60M(基准)', '3.25', 4],
 ['C', '渠道结构重构·DTC+社媒主导', '渠道模式重构',
  '降低Amazon系依赖（占比50.95%→48%路径），将平台收入向DTC/TikTok迁移，改善费率留存与用户资产',
  inv_tot['C'], '年增量利润US$0.55M(2028基准)', '3.50', 2],
 ['D', '供应链纵向一体化·ODM私有品牌', '供应链/商业模式升级',
  '对消耗品+喂养+洗护（收入占比62%）推进ODM与私有品牌，COGS率54%→50%，提升毛利与定价权',
  inv_tot['D'], '年增量利润US$0.58M(2028)', '3.35', 3],
]
style_sheet(ws, hdr, data, [7, 30, 18, 60, 18, 26, 10, 8],
 '棉朵BloomBaby · 2026-2028公司战略选项方案——选项总览',
 notes=['口径：①投入单位USD；②2028E收入/价值为基准情景测算值；③加权总分=五维加权（市场空间25/资源匹配25/风险可控20/协同效应15/时间窗口15）；④排序按加权总分降序。'], freeze=4)

ws = wb.create_sheet('分年投入测算')
hdr = ['选项', '2026投入(USD)', '2027投入(USD)', '2028投入(USD)', '三年累计(USD)', '年度上限校验', '审批提示']
data = []
for k, name in [('A', '东南亚深耕'), ('B', '高端化跃迁'), ('C', '渠道重构'), ('D', '供应链一体化')]:
    inv = INV[k]
    chk = '通过' if all(inv[y] <= ANNUAL_ENV for y in YEARS) else '超限'
    appr = 'G1已董事会备案' if k == 'A' else ('单项>500k须董事会' if inv[2026] > 500_000 else '战略委员会')
    data.append([k + ' ' + name, inv[2026], inv[2027], inv[2028], inv_tot[k], chk, appr])
data.append(['A+C组合', INV['A'][2026] + INV['C'][2026], INV['A'][2027] + INV['C'][2027],
             INV['A'][2028] + INV['C'][2028], inv_tot['A'] + inv_tot['C'],
             '通过' if all(INV['A'][y] + INV['C'][y] <= ANNUAL_ENV for y in YEARS) else '超限',
             '组合年投入2026=3.8M≤4.2M'])
style_sheet(ws, hdr, data, [22, 16, 16, 16, 18, 14, 40],
 '棉朵BloomBaby · 分年投入测算（USD）',
 notes=['口径：①年度上限=战略专项预算US$4,200,000/年；②A类2026年投入US$2.8M为东南亚专项决议预算；③组合行=A+C两选项合并投入测算。'], freeze=4)

ws = wb.create_sheet('收入价值测算')
hdr = ['选项', '测算方法', '2026E', '2027E', '2028E', '三年累计', '情景说明']
data = []
for k, opt, mk in [('A', '东南亚深耕', SEA_MKT), ('B', '高端化跃迁', PRE_MKT)]:
    som = SEA_SOM if k == 'A' else PRE_SOM
    for s in SCENS:
        vals = [round(mk[y] * som[s], 2) for y in YEARS]
        data.append([f'{k} {opt}({s})', f'可及市场×SOM{s}', vals[0], vals[1], vals[2],
                     round(sum(vals), 2), f'SOM={som[s]*100:.2f}%'])
data.append(['C 渠道重构(基准)', '迁移GMV×费率差+迁移收入×新客贡献',
             round(profC[2026]['基准'], 3), round(profC[2027]['基准'], 3), round(profC[2028]['基准'], 3),
             round(cumC['基准'], 3), '单位=年增量利润USD M；保守/乐观见口径说明'])
data.append(['C 渠道重构(保守)', '同上(迁移15%)', round(profC[2026]['保守'], 3), round(profC[2027]['保守'], 3),
             round(profC[2028]['保守'], 3), round(cumC['保守'], 3), '迁移15%爬坡'])
data.append(['C 渠道重构(乐观)', '同上(迁移35%)', round(profC[2026]['乐观'], 3), round(profC[2027]['乐观'], 3),
             round(profC[2028]['乐观'], 3), round(cumC['乐观'], 3), '迁移35%爬坡'])
data.append(['D 供应链一体化', 'COGS节约+私有品牌溢价×增量毛利', round(profD[2026]['稳态'], 3),
             round(profD[2027]['稳态'], 3), round(profD[2028]['稳态'], 3), round(cumD, 3),
             '单位=年增量利润USD M；稳态口径'])
style_sheet(ws, hdr, data, [24, 40, 12, 12, 12, 14, 30],
 '棉朵BloomBaby · 收入与价值测算（USD M）',
 notes=['口径：①A/B为收入测算（可及市场×SOM），C/D为增量利润测算（非收入）；②SOM三档取自附件02；③C类2028迁移比例保守15%/基准25%/乐观35%按40/70/100%爬坡；④D类为稳态测算，首年达成率低于稳态。'], freeze=4)

ws = wb.create_sheet('五维评分矩阵')
hdr = ['选项', '市场空间(25%)', '资源匹配(25%)', '风险可控(20%)', '协同效应(15%)', '时间窗口(15%)', '加权总分', '排序']
scores = {
 'A': [5, 4, 3, 4, 5], 'B': [4, 3, 3, 3, 3], 'C': [2, 4, 4, 4, 4], 'D': [2, 4, 4, 4, 3]}
w = [0.25, 0.25, 0.20, 0.15, 0.15]
names = {'A': '东南亚深耕', 'B': '高端化跃迁', 'C': '渠道重构', 'D': '供应链一体化'}
data = []
for k in ['A', 'C', 'D', 'B']:
    s = scores[k]
    tot = round(sum(a * b for a, b in zip(s, w)), 2)
    data.append([k + ' ' + names[k]] + s + [tot, {'A': 1, 'C': 2, 'D': 3, 'B': 4}[k]])
style_sheet(ws, hdr, data, [18, 14, 14, 14, 14, 14, 12, 8],
 '棉朵BloomBaby · 五维评分矩阵（OPT-06）',
 notes=['口径：①各维1-5分；②加权总分=市场空间×0.25+资源匹配×0.25+风险可控×0.20+协同效应×0.15+时间窗口×0.15；③得分依据：A市场5（可及市场与SOM基准收入四项最大、2026Q2首发窗口明确）/时间5；C市场2（不新增可及市场）/资源风险协同均衡；D市场2（不创造新市场）；B周期长拉低时间与资源分。'], freeze=4)

ws = wb.create_sheet('风险与假设')
hdr = ['选项', '关键假设', '主要风险', '缓解措施', '退出/调整条件']
data = [
 ['A 东南亚深耕', 'SOM基准0.15%可达；首批品类服饰+喂养2026Q2如期上线；印尼2027准入条件成熟；SEA可及市场2028E=5,000M',
  '①东南亚竞争加剧（本土品牌+Shopee生态绑定深）②认证周期延误影响品类扩张③汇率THB/VND波动④跨境直邮成本上升（de minimis类政策外溢）',
  '首批品类规避高合规门槛品类；泰国首发验证后越南跟进；本地仓Q3评估建仓对冲直邮成本；分阶段投入控制敞口',
  '上线后90天GMV<预期50%启动复盘；连续两季未达标降级为维持观察（沿用SEA-RC-06）'],
 ['B 高端化跃迁', '高端细分可及市场2028E=2,400M；SOM基准0.15%；高端化溢价可兑现；现有供应链质量可支撑高端定位',
  '①高端市场竞争（国际品牌+Amazon private label）②高端化转化率不及预期③产品升级投入回收期长④汇率与关税侵蚀溢价',
  '聚焦差异化品类（喂养材质/家居功能/洗护成分）而非全面提价；小批量高端线先行验证；价格带分层避免主品类动销受损',
  '高端线上线6个月动销<目标30%则收缩SKU并重评定位'],
 ['C 渠道结构重构', '平台收入迁移不损失动销；DTC/TikTok费率留存优势可兑现；迁移客户复购率+8%可实现',
  '①Amazon系流量依赖无法完全迁移②迁移期双渠道运营成本叠加③平台政策变化（佣金/广告费）④独立站流量获取成本高企',
  '迁移采取"新增量优先"策略（DTC/TikTok增量而非存量迁移）；达人矩阵与内容沉淀降低获客成本；保留Amazon基本盘不做硬迁移',
  '迁移后12个月该部分毛利未改善则暂停扩张并复盘渠道经济模型'],
 ['D 供应链纵向一体化', 'COGS率可从54%降至50%；私有品牌转化30%适用SKU可行；ODM质量与交期可控',
  '①ODM供应商质量与交期风险②私有品牌认知度建设周期长③转产对现有品牌款动销的挤占④认证/合规成本转嫁',
  '先在消耗品（A级供应链）试点私有品牌；保留品牌款与私有品牌双线；小批量试产验证后再放量',
  '试点SKU连续两季毛利未达标则回退ODM模式并重估私有品牌策略'],
]
style_sheet(ws, hdr, data, [16, 56, 56, 50, 44],
 '棉朵BloomBaby · 战略选项风险与假设清单',
 notes=['口径：①每选项关键假设≥3条、风险≥3条；②合规门槛=高市场（东南亚出行/健康）已在A类首批品类规避；③退出条件与既有SEA-RC-06/预算调整规则衔接。'], freeze=4)

ws = wb.create_sheet('推荐组合与行动')
hdr = ['事项', '内容', '依据']
data = [
 ['加权排序', 'A东南亚深耕4.20 > C渠道重构3.50 > D供应链一体化3.35 > B高端化跃迁3.25', '五维评分矩阵'],
 ['推荐组合', 'A+C双主航道（2026即启动）：A贡献最大市场增量且2026Q2首发窗口明确，C直接降低Amazon系50.95%平台依赖并为东南亚DTC打底；2027年A进入稳态后评估追加B（2027年A+B+C=4.20M恰达上限；2026年A+B+C=5.0M>4.2M不可行）；D为弹性选项（2028或B轮专项后启动）', '评分排序+组合预算校验（A+C年投入2026=3.8M/2027=2.7M/2028=1.8M均≤4.2M）'],
 ['不单选的理由', 'A单押新市场执行风险集中、C单做缺市场增量弹性；A+C组合互补且逐年预算可行', '风险分散原则'],
 ['首年行动清单', '①A：2026Q2泰国+越南首发，首批9个可直接售SKU上架（排除认证周期>6个月品类）②A：东南亚团队6人到位+本地化培训；启动泰/越本地KOL与Shopee/Lazada渠道谈判③A：东南亚仓选址评估启动（Q3决策节点）④C：独立站DTC升级上线+达人矩阵首批签约⑤C：迁移客户标签与次年复购追踪体系上线；2026迁移爬坡至目标比例40%⑥2027滚动评审按90天GMV规则复盘', '首年里程碑'],
 ['待董事会/战略委员会决策', 'A+C组合分年投入2026=US$3,800,000（≤4.2M上限），其中A项US$2.8M为东南亚专项决议延续、C项US$1.0M中独立站改造/达人投放等单项>500k须按SB-06阈值审批', '审批路径'],
]
style_sheet(ws, hdr, data, [24, 80, 40],
 '棉朵BloomBaby · 推荐组合与首年行动清单',
 notes=['口径：①推荐为基准情景下的决策建议；②组合投入已按OPT-03年度上限校验；③最终决策权在董事会/战略委员会。'], freeze=4)

ws = wb.create_sheet('口径说明')
notes = [
 f'1. 分析基准日{ASOF}；财务数据截至{CUTOFF}（2025-11/12为模型估算）；2027/2028为中期经营推演。',
 f'2. 收入基线：FY2024 US${W.REV_FY24/1e6:.2f}M、FY2025E US${W.REV_FY25E/1e6:.2f}M（同比+{W.REV_FY25E_YOY:.1f}%）、2026计划US$12.0M、2027/2028推演US$15.0M/18.0M。',
 '3. 选项A收入=东南亚可及市场(2026:3,100/2027:4,000/2028:5,000M)×SOM(0.08%/0.15%/0.25%)；基准三年累计US$18.15M。',
 '4. 选项B收入=高端细分可及市场(2026:1,900/2027:2,150/2028:2,400M)×SOM(0.08%/0.15%/0.30%)；基准三年累计US$9.68M。',
 '5. 选项C为增量利润测算：2028基准年增量US$0.55M（迁移25%×费率差14pp+新客贡献8%），三年累计US$1.05M；保守/乐观2028年=US$0.33M/0.77M。',
 '6. 选项D为增量利润测算：2028年US$0.58M（三年累计US$1.45M），=COGS节约(62%收入×4pp)+私有品牌溢价收入(30%×8%)×(1-目标COGS率50%)。',
 '7. 投入：A=5.3M/B=4.0M/C=3.0M/D=2.9M（USD，三年累计）；A+C组合年投入2026=3.8M≤4.2M上限。',
 '8. 评分：A 4.20>C 3.50>D 3.35>B 3.25；推荐A+C双主航道，B 2027评估追加，D弹性。',
]
for i, t in enumerate(notes, 1):
    ws.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '2026-2028公司战略选项方案.xlsx'))

# ============ derived.json ============
json.dump(dict(
    asof=ASOF, rev_path=REV_PATH, rev_fy25e=W.REV_FY25E, rev_fy25e_usd_m=round(W.REV_FY25E / 1e6, 3),
    sea_mkt=SEA_MKT, pre_mkt=PRE_MKT, sea_som=SEA_SOM, pre_som=PRE_SOM,
    rev_a={s: {str(y): round(revA[y][s], 3) for y in YEARS} for s in SCENS},
    rev_b={s: {str(y): round(revB[y][s], 3) for y in YEARS} for s in SCENS},
    cum_a=cumA, cum_b=cumB,
    prof_c={s: {str(y): round(profC[y][s], 3) for y in YEARS} for s in SCENS},
    prof_d={str(y): round(profD[y]['稳态'], 3) for y in YEARS}, cum_d=round(cumD, 3),
    inv=INV, inv_tot=inv_tot,
    scores=scores, totals={k: round(sum(a * b for a, b in zip(scores[k], w)), 2) for k in scores},
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

print('A base:', {y: round(revA[y]['基准'], 2) for y in YEARS}, 'cum', round(cumA['基准'], 2))
print('B base:', {y: round(revB[y]['基准'], 2) for y in YEARS}, 'cum', round(cumB['基准'], 2))
print('C base:', {y: round(profC[y]['基准'], 3) for y in YEARS}, 'cum', round(cumC['基准'], 3))
print('D:', {y: round(profD[y]['稳态'], 3) for y in YEARS}, 'cum', round(cumD, 3))
print('INV:', inv_tot, 'scores:', {k: round(sum(a*b for a,b in zip(scores[k],w)),2) for k in scores})
