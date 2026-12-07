#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056581847125800 · 公司战略与年度规划工作流/配置战略资源预算
场景：2025-11-01 董事会原则批准2026年度经营计划与战略专项预算框架，
战略与规划部须按预算配置规则 SB-01~10 对7项战略举措完成预算分配，
输出《2026年度战略资源预算配置方案》。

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

# ============ 附件01 2026年度经营计划与收入目标 ============
wb = openpyxl.Workbook()
# Sheet1 分渠道年度目标
ws = wb.active; ws.title = '分渠道年度目标'
hdr = ['渠道编码', '渠道名称', '结算币种', 'FY2025E收入(USD)', '2026目标(USD)', '目标同比%', '备注']
data = []
CH_TARGET = {'AMZ-US': 3_600_000, 'AMZ-EU': 2_300_000, 'DTC': 2_000_000,
             'TT': 1_900_000, 'ML': 800_000, 'TM': 1_400_000}
for ch in W.W73.CH_ORDER:
    fy = W.CH_FY25E[ch]; tgt = CH_TARGET[ch]
    data.append([ch, W.W73.CHANNELS[ch]['name'], W.W73.CHANNELS[ch]['ccy'], fy, tgt,
                 round((tgt / fy - 1) * 100, 1), ''])
data.append(['合计', '—', 'USD', W.REV_FY25E, sum(CH_TARGET.values()),
             round((sum(CH_TARGET.values()) / W.REV_FY25E - 1) * 100, 1),
             '2026目标US$12,000,000与分渠道加总一致'])
style_sheet(ws, hdr, data, [10, 30, 8, 18, 16, 12, 40],
 '棉朵BloomBaby · 附件01-1 2026年度分渠道收入目标（管理口径，USD）',
 notes=['口径说明：①FY2025E=2025-01~10实际+2025-11/12模型估算；②2026目标为董事会2025-10-28原则批准的年度经营计划；③目标同比=2026目标÷FY2025E−1，分母为该渠道FY2025E收入。'], freeze=4)

# Sheet2 分季度拆分
ws = wb.create_sheet('分季度收入计划')
QW = {'Q1': 0.21, 'Q2': 0.23, 'Q3': 0.25, 'Q4': 0.31}
hdr = ['渠道编码', '渠道名称'] + [f'{q}收入(USD)' for q in QW] + ['全年合计(USD)', '季度权重说明']
data = []
for ch in W.W73.CH_ORDER:
    tgt = CH_TARGET[ch]
    qs = [round(tgt * QW[q]) for q in QW]
    data.append([ch, W.W73.CHANNELS[ch]['name']] + qs + [sum(qs), 'Q1~Q4权重21/23/25/31%'])
qt = [sum(round(CH_TARGET[ch] * QW[q]) for ch in W.W73.CH_ORDER) for q in QW]
data.append(['合计', '—'] + qt + [sum(qt), '权重合计100%，四舍五入到美元'])
style_sheet(ws, hdr, data, [10, 30, 14, 14, 14, 14, 16, 30],
 '棉朵BloomBaby · 附件01-2 2026年度分季度收入计划（USD）',
 notes=['口径说明：①季度权重Q1=21%、Q2=23%、Q3=25%、Q4=31%（Q4含双11/黑五/圣诞大促季）；②各渠道季度额=年度目标×权重，取整到美元；③合计行=六渠道加总。'], freeze=4)

# Sheet3 损益与编制目标
ws = wb.create_sheet('损益与编制目标')
hdr = ['指标', '2026目标', '口径/说明']
data = [
 ['确认收入目标(USD)', W.PLAN_2026['rev_target'], '六渠道合计US$12,000,000'],
 ['毛利率目标%', W.PLAN_2026['gm_target'], '较FY2025E实际45.8%提升1.2pp'],
 ['净利率目标%', W.PLAN_2026['nm_target'], '目标净利润US$1,320,000'],
 ['年末全职编制', W.PLAN_2026['headcount_end'], '现有120人+净增20人（SEA6/研发4/DTC3/其他7）'],
 ['Q4大促外包客服', '+50人(临时)', '沿用既有口径，不计入全职编制'],
 ['东南亚站上线时点', '2026Q2', '泰国首发、越南跟进；首批品类=服饰+喂养'],
]
style_sheet(ws, hdr, data, [26, 20, 60],
 '棉朵BloomBaby · 附件01-3 2026年度经营计划摘要',
 notes=['口径说明：①本表为董事会批准的计划目标，非承诺；②净利润=收入目标×净利率目标；③编制净增含东南亚团队6人（SEA专项决议）。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_2026年度经营计划与收入目标.xlsx'))

# ============ 附件02 战略举措清单与资源需求 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '举措总览'
hdr = ['举措编号', '举措名称', '总需求(USD)', '管理层优先级', '首年投入(USD)',
       '三年累计增量净利(USD)', '投入产出比(三年净利/首年投入)',
       '商品中心', '供应链中心', '品牌营销中心', '海外运营中心', '财务法务部', '总部综合',
       'Q1比例', 'Q2比例', 'Q3比例', 'Q4比例', '说明']
data = []
for g in W.INITIATIVES:
    roi = g['np3y'] / g['yr1']
    row = [g['id'], g['name'], g['demand'], g['prio'], g['yr1'], g['np3y'], round(roi, 2)]
    row += [g['cost'].get(d, 0) for d in W.DEPTS]
    row += [g['spend']['Q1'], g['spend']['Q2'], g['spend']['Q3'], g['spend']['Q4'], g['desc']]
    data.append(row)
style_sheet(ws, hdr, data, [9, 34, 14, 12, 14, 20, 18, 11, 11, 12, 13, 11, 10, 9, 9, 9, 9, 50],
 '棉朵BloomBaby · 附件02-1 战略举措清单（2026年度申报，7项）',
 notes=['口径说明：①总需求=该举措2026-2028三年期累计投入申报额；②投入产出比=三年累计增量净利÷首年投入，保留2位小数；③成本归口列=预算归口部门科目（含人力/外部服务/履约/认证等全部投入，非仅人力成本）；④分季度比例=各季度投入占该举措总需求比例，四项合计100%；⑤优先级为管理层2025-10-27战略会预分级。'], freeze=4)

ws = wb.create_sheet('成本归口明细')
hdr = ['举措编号', '举措名称'] + W.DEPTS + ['合计(USD)', '与总需求差异']
data = []
for g in W.INITIATIVES:
    dept_sum = sum(g['cost'].values())
    data.append([g['id'], g['name']] + [g['cost'].get(d, 0) for d in W.DEPTS] +
                [dept_sum, g['demand'] - dept_sum])
data.append(['合计', '—'] + [sum(g['cost'].get(d, 0) for g in W.INITIATIVES) for d in W.DEPTS] +
            [sum(sum(g['cost'].values()) for g in W.INITIATIVES),
             sum(g['demand'] for g in W.INITIATIVES) - sum(sum(g['cost'].values()) for g in W.INITIATIVES)])
style_sheet(ws, hdr, data, [9, 34] + [11] * 6 + [12, 14],
 '棉朵BloomBaby · 附件02-2 举措成本归口明细（USD）',
 notes=['口径说明：①成本归口=预算科目归口，不代表该部门年度预算上限；②"与总需求差异"=总需求−归口合计，正值为未归口余额（含机动与不可预见费）。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_战略举措清单与资源需求.xlsx'))

# ============ 附件03 2025年成本基线与编制 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '部门编制'
hdr = ['部门', '编制人数', '负责人', '备注']
data = [[o[0], o[1], o[2], 'Q4大促外包客服+50人(临时)' if o[0] == '海外运营中心' else '']
        for o in W.W73.ORG]
data.append(['合计', W.W73.HEADCOUNT_FTE, '—', '全职编制；外包不计入'])
style_sheet(ws, hdr, data, [18, 12, 12, 40],
 '棉朵BloomBaby · 附件03-1 组织编制（截至2025-11-01）',
 notes=['口径说明：①编制=全职员工数；②2026年末计划140人，净增20人：东南亚6/研发4/DTC3/其他7；③Q4外包客服+50人临时用工不计编制。'], freeze=4)

ws = wb.create_sheet('期间费用结构')
# FY2025E opex = Q1~Q3实际 + Q4估算
OPEX_FY25E = r2(sum(p['opex'] for p in W.PNL_Q123) + W.Q4_REV * W.Q4_OPEX_RATE)
COST_STRUCT = [('人力成本', 0.52), ('广告与营销投放', 0.21), ('履约与仓储物流', 0.14),
               ('研发与系统投入', 0.08), ('行政与合规费用', 0.05)]
hdr = ['费用科目', '占期间费用比重%', 'FY2025E金额(USD)', '说明']
data = [[n, p * 100, r2(OPEX_FY25E * p), ''] for n, p in COST_STRUCT]
data.append(['期间费用合计', 100.0, OPEX_FY25E, 'FY2025E确认收入的33.5%'])
data.append(['FY2025E确认收入', '', W.REV_FY25E, '2025-01~12，其中11/12月为模型估算'])
data.append(['FY2025E净利润', '', W.FY25E_NET, '净利率10.4%'])
style_sheet(ws, hdr, data, [22, 18, 20, 50],
 '棉朵BloomBaby · 附件03-2 FY2025E期间费用结构（管理口径，USD）',
 notes=['口径说明：①期间费用=FY2025E收入×33.5%（2025Q2起既定费率口径）；②科目占比为财务部2025-10月滚动预算口径；③本表为日常运营费用基线，战略专项预算另行列支，不得挤占。'], freeze=4)

ws = wb.create_sheet('增量编制计划')
hdr = ['序号', '归口举措', '岗位方向', '净增人数', '人均综合成本(USD/年)', '首年人力成本(USD)', '说明']
data = [
 [1, 'G1 东南亚站', '泰国运营×2/越南运营×2/跨境供应链×1/本地化运营×1', 6, 26000, 156000,
  'SEA专项决议编制6人，人均成本按杭州+海外混合口径'],
 [2, 'G5 新品研发', '产品经理/结构工程师/打样跟进', 4, 30000, 120000,
  'B轮"产品研发与新品类"用途配套'],
 [3, 'G3 DTC品牌升级', '独立站运营/内容编辑/CRM', 3, 24000, 72000,
  'G3若未获预算则顺延，编制不激活'],
 [4, '其他战略配套', '数据/合规/中台支持', 7, 26000, 182000,
  '含数据中台G6与平台合规人力'],
 ['合计', '—', '—', 20, '—', 530000, '年末编制120→140人'],
]
style_sheet(ws, hdr, data, [8, 18, 44, 12, 20, 20, 50],
 '棉朵BloomBaby · 附件03-3 2026年增量编制计划（USD）',
 notes=['口径说明：①净增20人=年末140−现有120；②人均综合成本含薪酬/社保/福利，不含外包；③首年人力成本=净增人数×人均成本，实际按入职月份折算。'], freeze=4)
wb.save(os.path.join(ATT, '附件03_2025年成本基线与编制.xlsx'))

# ============ 附件04 预算配置规则与审批权限 ============
RULES = [
 ['SB-01', '预算总额与资金来源',
  '2026年度战略专项预算总额=US$4,200,000；资金来源=B轮战略储备金US$3,000,000（B轮US$30M×用途-战略储备金10%）+经营现金流配套US$1,200,000（财务部测算2026年可用战略配套现金上限）；专项预算仅用于战略举措，不得挪用至日常运营费用',
  '附件05资金决议'],
 ['SB-02', '机动金底线',
  '战略机动金≥预算总额10%=US$420,000，单独列支，不分配给任何举措；机动金动用须CEO+CFO联签',
  '保底条款'],
 ['SB-03', '举措优先级与保障顺序',
  '按P0>P1>P2顺序保障：P0举措全额保障；P1举措按投入产出比（=三年累计增量净利÷首年投入）降序，剩余额度≥单项总需求时全额保障，不足则该项顺延2027（不部分保障）；P2举措仅在全部P1获得全额保障且剩余额度≥单项总需求50%时，按50%上限保障，否则顺延2027',
  '确定性分配算法'],
 ['SB-04', '可分配额度',
  '可分配额度=预算总额−机动金底线=US$4,200,000−US$420,000=US$3,780,000；分配后若有剩余额度，自动并入机动金',
  'SB-01/SB-02联动'],
 ['SB-05', '投入产出比口径',
  '投入产出比=三年累计增量净利÷首年投入；三年累计增量净利与首年投入取自附件02申报值；同优先级内按该比值降序，无并列时按总需求升序',
  '排序键定义'],
 ['SB-06', '审批权限',
  '单项举措保障额度>US$500,000须提交董事会批准；≤US$500,000由战略委员会批准；顺延2027举措不占用2026审批额度，列入2027滚动评审',
  '分级授权'],
 ['SB-07', '人力科目约束',
  '举措成本归口为预算科目（含人力/外部/履约/认证全部投入）；其中人力部分须与附件03增量编制计划匹配——G1对应SEA团队6人、G5对应研发4人、G3对应DTC 3人，编制未激活的举措其人力成本不得计入当年预算',
  '编制联动'],
 ['SB-08', '分季度拨付上限',
  '各季度累计拨付≤预算总额对应比例：Q1≤25%、Q2≤50%、Q3≤75%、Q4≤100%；各举措按附件02分季度比例执行，机动金不纳入拨付计划',
  '现金流管理'],
 ['SB-09', '预算调整',
  '单项举措保障额度调增>10%或总额调增>5%须重新履行SB-06审批；调减不需审批但须报战略委员会备案',
  '变更控制'],
 ['SB-10', '未分配额度处理',
  '分配完成后仍有剩余额度的，并入机动金；机动金最终余额=机动金底线+未分配余额，须在配置方案中单独列示',
  '余量归集'],
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '预算配置规则'
hdr = ['规则编号', '规则名称', '规则内容', '关联条款']
data = [list(r) for r in RULES]
style_sheet(ws, hdr, data, [10, 20, 110, 16],
 '棉朵BloomBaby · 附件04 2026年度战略专项预算配置规则 SB-01~10（2025-10-28董事会批准）',
 notes=['说明：①本规则集为2026年度战略专项预算分配的唯一判定依据；②规则执行顺序=SB-01确定总额→SB-02/04确定可分配额度→SB-03/05按优先级与ROI分配→SB-10归集余量→SB-06确定审批路径→SB-07/08/09为约束校验。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_预算配置规则与审批权限.xlsx'))

# ============ 附件05 资金来源与现金约束 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '资金决议'
hdr = ['项目', '金额(USD)', '说明']
data = [
 ['战略专项预算总额', W.BUDGET_2026['envelope'], '董事会2025-10-28决议'],
 ['其中：B轮战略储备金', W.BUDGET_2026['series_b_reserve'], 'B轮US$30M×资金用途-战略储备金10%'],
 ['其中：经营现金流配套', W.BUDGET_2026['operating_cash'], '财务部测算2026年可用战略配套现金上限'],
 ['机动金底线(10%)', W.BUDGET_2026['reserve_floor'], 'SB-02'],
 ['可分配额度', W.BUDGET_2026['allocatable'], '总额−机动金底线'],
 ['B轮融资总额', W.W73.SERIES_B['amount_usd'], '2026Q1计划交割，领投方独家谈判中'],
 ['B轮投后估值', W.W73.SERIES_B['post_money_usd'], '—'],
]
style_sheet(ws, hdr, data, [34, 18, 50],
 '棉朵BloomBaby · 附件05-1 2026年度战略专项预算资金决议',
 notes=['口径说明：①B轮资金2026Q1交割，战略专项预算跨2026年度使用；②经营现金流配套=财务部基于2026E净利US$1,320,000与营运资金需求测算的上限，非承诺额度；③专项预算与日常运营预算分账管理。'], freeze=4)

ws = wb.create_sheet('现金与营运约束')
hdr = ['项目', '数值', '说明']
data = [
 ['2025-10-31货币资金余额(USD)', W.W73.CASH_2025_10_31, '银行存款+第三方支付备付金，不含受限资金'],
 ['2026E净利润目标(USD)', W.PLAN_2026['net_profit'], '收入12.0M×净利率11%'],
 ['Q4大促备货资金需求(USD)', 900000, '双11/黑五/圣诞备货高峰，财务部测算'],
 ['最低现金安全线(USD)', 2500000, '覆盖3个月期间费用+应急'],
 ['结论性约束', '战略专项拨付不得导致现金余额跌破安全线', '财务部月度监控'],
]
style_sheet(ws, hdr, data, [40, 20, 60],
 '棉朵BloomBaby · 附件05-2 现金与营运资金约束',
 notes=['口径说明：①现金余额为2025-10-31快照；②安全线=3个月期间费用（FY2025E期间费用US$2,717,034÷12×3≈US$679,259）上浮至US$2,500,000含应急缓冲；③B轮交割前战略拨付以自有现金安排。'], freeze=4)
wb.save(os.path.join(ATT, '附件05_资金来源与现金约束.xlsx'))

# ============ deliverable ============
ALLOC, RESERVE_FINAL, UNALLOC = W.ALLOC, W.RESERVE_FINAL, W.UNALLOC
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '预算配置总览'
hdr = ['项目', '金额(USD)', '占比%', '说明']
alloc_total = sum(v['funded'] for v in ALLOC.values())
data = [
 ['战略专项预算总额', W.BUDGET_2026['envelope'], 100.0, '董事会2025-10-28决议'],
 ['其中：B轮战略储备金', W.BUDGET_2026['series_b_reserve'], 71.4, 'B轮US$30M×10%'],
 ['其中：经营现金流配套', W.BUDGET_2026['operating_cash'], 28.6, '财务部测算上限'],
 ['机动金底线(SB-02)', W.BUDGET_2026['reserve_floor'], 10.0, '总额10%'],
 ['可分配额度(SB-04)', W.BUDGET_2026['allocatable'], 90.0, '总额−机动金底线'],
 ['举措实际分配合计', alloc_total, round(alloc_total / W.BUDGET_2026['envelope'] * 100, 1),
  'G1+G5全额，其余顺延'],
 ['机动金最终余额(SB-10)', RESERVE_FINAL, round(RESERVE_FINAL / W.BUDGET_2026['envelope'] * 100, 1),
  '底线420,000+未分配230,000'],
 ['校验', '—', '—', f'分配{alloc_total:,}+机动金{RESERVE_FINAL:,}=总额{W.BUDGET_2026["envelope"]:,}'],
]
style_sheet(ws, hdr, data, [30, 16, 10, 60],
 '棉朵BloomBaby · 2026年度战略资源预算配置方案（基准日2025-11-01）',
 notes=['口径：①金额USD；②占比分母=战略专项预算总额US$4,200,000；③分配规则SB-01~10见附件04。'], freeze=4)

ws = wb.create_sheet('举措分配明细')
hdr = ['举措编号', '举措名称', '优先级', '总需求(USD)', '首年投入(USD)',
       '三年累计增量净利(USD)', '投入产出比', '保障额度(USD)', '保障状态', '审批路径', '顺延/说明']
data = []
for g in W.INITIATIVES:
    a = ALLOC[g['id']]
    appr = '董事会' if a['funded'] > W.BUDGET_2026['board_threshold'] else ('战略委员会' if a['funded'] > 0 else '—')
    note = ''
    if g['id'] == 'G1':
        note = 'SEA专项决议预算上限280万美元，恰为全额'
    elif g['id'] == 'G5':
        note = '对齐B轮产品研发用途30%'
    elif a['status'].startswith('顺延'):
        note = '列入2027滚动评审首位候选'
    data.append([g['id'], g['name'], g['prio'], g['demand'], g['yr1'], g['np3y'],
                 round(g['np3y'] / g['yr1'], 2), a['funded'], a['status'], appr, note])
style_sheet(ws, hdr, data, [9, 36, 8, 14, 14, 20, 12, 14, 22, 12, 40],
 '棉朵BloomBaby · 战略举措预算分配明细（USD）',
 notes=['口径：①投入产出比=三年累计增量净利÷首年投入；②P1按ROI降序=G4(3.00)>G2(2.45)>G3(2.00)；③剩余额度230,000<任一P1需求，全部顺延；④P2因P1未全额保障自动顺延（SB-03）。'], freeze=4)

ws = wb.create_sheet('部门预算汇总')
hdr = ['预算归口部门', 'G1东南亚站', 'G5新品研发', '保障合计(USD)', '占已分配比重%', '备注']
data = []
funded_ids = [g['id'] for g in W.INITIATIVES if ALLOC[g['id']]['funded'] > 0]
for d in W.DEPTS:
    v1 = W.INIT_BY_ID['G1']['cost'].get(d, 0)
    v5 = W.INIT_BY_ID['G5']['cost'].get(d, 0)
    tot = v1 + v5
    data.append([d, v1, v5, tot, round(tot / alloc_total * 100, 1), ''])
data.append(['合计', W.INIT_BY_ID['G1']['demand'], W.INIT_BY_ID['G5']['demand'], alloc_total, 100.0,
             '机动金650,000不归口部门'])
style_sheet(ws, hdr, data, [18, 14, 14, 16, 16, 30],
 '棉朵BloomBaby · 已保障举措部门预算归口汇总（USD）',
 notes=['口径：①归口金额=举措成本归口科目×保障比例（G1/G5均全额=100%）；②机动金单独列支不归口；③部门归口≠部门年度预算上限，仅为战略专项归口参考。'], freeze=4)

ws = wb.create_sheet('分季度拨付计划')
hdr = ['举措编号', '举措名称', 'Q1拨付(USD)', 'Q2拨付(USD)', 'Q3拨付(USD)', 'Q4拨付(USD)', '合计(USD)']
data = []
q_tot = [0, 0, 0, 0]
for g in W.INITIATIVES:
    a = ALLOC[g['id']]
    if a['funded'] <= 0:
        continue
    qs = [round(g['demand'] * g['spend'][q]) for q in ('Q1', 'Q2', 'Q3', 'Q4')]
    for i in range(4):
        q_tot[i] += qs[i]
    data.append([g['id'], g['name']] + qs + [sum(qs)])
data.append(['合计', '—'] + q_tot + [sum(q_tot)])
# caps check rows
caps = W.BUDGET_2026['disburse_caps']
cum = 0
cap_rows = []
for i, q in enumerate(('Q1', 'Q2', 'Q3', 'Q4')):
    cum += q_tot[i]
    cap_rows.append([f'{q}累计拨付', cum, f'上限{caps[q]*100:.0f}%={W.BUDGET_2026["envelope"]*caps[q]:,.0f}',
                     '通过' if cum <= W.BUDGET_2026['envelope'] * caps[q] + 1 else '超限'])
data += [['—'] * 7]
data += cap_rows
style_sheet(ws, hdr, data, [9, 30, 14, 14, 14, 14, 14],
 '棉朵BloomBaby · 2026年度战略专项分季度拨付计划（USD）',
 notes=['口径：①各举措季度拨付=总需求×附件02分季度比例（全额保障项）；②累计拨付上限=预算总额×SB-08比例；③机动金不纳入拨付；④顺延举措当年拨付为0。'], freeze=4)

ws = wb.create_sheet('审批路由与建议')
hdr = ['事项', '金额/对象', '审批路径', '说明']
data = [
 ['G1东南亚站建设', 'US$2,800,000', '董事会（>500k）', 'SEA专项决议已原则批准，预算方案需董事会确认'],
 ['G5新品研发管线', 'US$750,000', '董事会（>500k）', '对齐B轮产品研发用途30%'],
 ['G2北美FBA扩容', 'US$650,000', '顺延2027', 'P1第2顺位，额度不足未保障'],
 ['G3 DTC品牌升级', 'US$480,000', '顺延2027', 'P1第3顺位，额度不足未保障'],
 ['G4 TikTok达人矩阵', 'US$520,000', '顺延2027', 'P1第1顺位（ROI=3.00最高）仍未获额度——预算刚性信号'],
 ['G6数据中台', 'US$380,000', '顺延2027', 'P2，P1未全额自动顺延'],
 ['G7墨西哥站优化', 'US$300,000', '顺延2027', 'P2，同上'],
 ['机动金', 'US$650,000', 'CEO+CFO联签动用', '底线420,000+未分配230,000'],
]
style_sheet(ws, hdr, data, [24, 18, 22, 60],
 '棉朵BloomBaby · 审批路由与管理建议',
 notes=['建议：①P1三项（G4/G2/G3合计US$1,650,000）全部顺延，建议管理层三选一决策——追加战略预算/将G1分两年实施释放额度/接受顺延并在2027滚动评审中优先保障；②机动金650,000建议保留至2026H1应急与大促专项，不预分配。'], freeze=4)

ws = wb.create_sheet('口径说明')
notes = [
 f'1. 核验基准日{ASOF}；财务数据截至{CUTOFF}（2025-11/12为模型估算）。',
 f'2. FY2025E确认收入US${W.REV_FY25E:,.0f}（2025-01~10实际US${W.REV_2510:,.0f}+11/12估算US${W.REV_2511+W.REV_2512:,.0f}），同比FY2024 US${W.REV_FY24:,.0f}为{W.REV_FY25E_YOY:.1f}%。',
 f'3. 战略专项预算总额US${W.BUDGET_2026["envelope"]:,}=B轮战略储备金US${W.BUDGET_2026["series_b_reserve"]:,}+经营现金流配套US${W.BUDGET_2026["operating_cash"]:,}。',
 '4. 分配结果：P0两项全额（G1 US$2,800,000+G5 US$750,000=US$3,550,000）；P1按ROI降序G4(3.00)>G2(2.45)>G3(2.00)，剩余额度US$230,000不足任一P1需求，三项全部顺延；P2因P1未全额自动顺延。',
 f'5. 机动金最终余额US${RESERVE_FINAL:,}=底线US${W.BUDGET_2026["reserve_floor"]:,}+未分配US${UNALLOC:,}；分配合计US${alloc_total:,}+机动金US${RESERVE_FINAL:,}=总额US${W.BUDGET_2026["envelope"]:,}。',
 '6. 分季度拨付Q1~Q4累计分别为US$710,000/US$1,775,000/US$2,840,000/US$3,550,000，均在SB-08上限内。',
 '7. 审批：G1/G5单项>US$500,000须董事会批准；顺延项列入2027滚动评审。',
]
for i, t in enumerate(notes, 1):
    ws.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '2026年度战略资源预算配置方案.xlsx'))

# ============ derived.json ============
json.dump(dict(
    asof=ASOF, cutoff=CUTOFF,
    rev_fy24=W.REV_FY24, rev_2510=W.REV_2510, rev_2511=W.REV_2511, rev_2512=W.REV_2512,
    rev_q4_25=W.REV_Q4_25, rev_fy25e=W.REV_FY25E, rev_fy25e_yoy=round(W.REV_FY25E_YOY, 2),
    fy25e_net=W.FY25E_NET, fy25e_gm=W.FY25E_GM, fy25e_nm=W.FY25E_NM,
    ch_fy25e=W.CH_FY25E, ch_fy25e_share=W.CH_FY25E_SHARE, ch_fy25e_yoy=W.CH_FY25E_YOY,
    plan=W.PLAN_2026, rev_2026_yoy=round(W.REV_2026_YOY, 2),
    budget=W.BUDGET_2026, alloc=W.ALLOC, reserve_final=RESERVE_FINAL, unalloc=UNALLOC,
    alloc_total=alloc_total,
    opex_fy25e=OPEX_FY25E,
    q_tot=q_tot, cum_q=[sum(q_tot[:i + 1]) for i in range(4)],
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

print('FY25E rev:', W.REV_FY25E, 'net:', W.FY25E_NET)
print('alloc_total:', alloc_total, 'reserve_final:', RESERVE_FINAL)
for g in W.INITIATIVES:
    print(g['id'], g['prio'], 'demand', g['demand'], 'funded', ALLOC[g['id']]['funded'], ALLOC[g['id']]['status'])
print('q_tot:', q_tot)
