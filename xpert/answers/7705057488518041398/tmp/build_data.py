#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057488518041398 · 零售损耗与防损工作流/制定零售防损措施（退货损耗专项）
场景：棉朵BloomBaby防损专员，2025-11-05双11期间，Q3退货损耗$6,240专项防损方案。
与任务2（全渠道七源综合方案）差异化：本题仅针对L3退货损耗，按退货原因4分类
+损失环节5段+12项措施库+RH规则+预算$45K约束。
产出 attachments(5份xlsx) + deliverables + tmp/derived.json，数字全部实算。
"""
import json, os, sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave44'))
import wave44_common as WC
from wave44_common import style_sheet, LOSS_CAT_NAME
from openpyxl import Workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 附件01 退货损耗原因分类（Q3 2025-07~09，采购成本USD） ============
# 原因 -> [7月,8月,9月]
REASON_M = {
 'S1': [950, 980, 800],    # 买家主观退货损耗（尺码/不喜欢/冲动）
 'S2': [480, 430, 430],    # 物流破损丢件退货损耗
 'S3': [450, 440, 420],    # 质量与描述不符退货损耗
 'S4': [200, 270, 390],    # 滥用退货损耗（穿着后退/部件缺失）
}
REASON_NAME = {'S1':'买家主观退货损耗','S2':'物流破损丢件退货损耗','S3':'质量与描述不符退货损耗','S4':'滥用退货损耗'}
MONTHS3 = ['2025-07','2025-08','2025-09']
REASON_Q = {k: sum(v) for k,v in REASON_M.items()}
MONTH_RET = {m: sum(REASON_M[k][i] for k in REASON_M) for i,m in enumerate(MONTHS3)}
Q3_RET_TOTAL = sum(REASON_Q.values())
assert Q3_RET_TOTAL == 6240
Q3_COGS = 577000          # 与任务2同口径 Q3 COGS
Q3_RET_RATE = Q3_RET_TOTAL / Q3_COGS          # 1.081%
# 退货件数/销售件数（附件01第二表）
CH_RET = [('Amazon US',1820,22100),('Amazon EU',940,11800),('独立站',760,5600),('TikTok Shop US/UK',1180,2100),('墨西哥站',400,900)]
# (渠道, 退货件数, 销售件数)
TOT_RET_UNITS = sum(x[1] for x in CH_RET)     # 5100
TOT_SALES_UNITS = sum(x[2] for x in CH_RET)   # 42500
RET_UNIT_RATE = TOT_RET_UNITS / TOT_SALES_UNITS  # 12.0%
Q4_SALES_UNITS_PLAN = 48000                   # Q4预计销售件数（双11）
Q4_COGS_PLAN = 720000                         # Q4预计COGS

# 损失环节拆分（informational，合计=6240）
STAGE = [('P1','签收即退/拒收损耗（未拆未开封退回无法二次销售）',980),
         ('P2','逆向运输破损与丢件损耗',740),
         ('P3','验货处置降级损耗（B/C级折价、重新贴标）',1890),
         ('P4','翻新重包装与上架成本损耗',1240),
         ('P5','滥用识别失败与报废销毁损耗',1390)]
assert sum(x[2] for x in STAGE) == 6240

# ============ 附件03 退货防损措施库（12项） ============
# (编号,措施,类别,目标源,预期拦截率,成本USD,责任部门,说明)
LIB = [
 ('RT-A1','商品详情页尺码对照表+使用场景图强化','A前端预防','S1',0.12,4000,'内容运营','减少尺码/场景不符退货发生'),
 ('RT-A2','退货政策前置确认勾选+7天无理由说明弹窗','A前端预防','S1',0.08,1500,'电商运营','下单前告知退货规则减少冲动退'),
 ('RT-A3','高退货率SKU listing优化+滞销款临时下架评估','A前端预防','S1',0.10,2000,'商品运营','针对TOP退货SKU优化标题图描述'),
 ('RT-B1','退货运输险全量投保+破损件快速理赔通道','B运输拦截','S2',0.35,6500,'逆向物流','转移物流破损损失并加速理赔'),
 ('RT-B2','高值SKU外箱防撞升级+气泡柱填充标准','B运输拦截','S2',0.25,5000,'包装组','降低逆向运输破损率'),
 ('RT-C1','退货验货AI图像分级+穿着/部件缺失识别','C验货处置','S4',0.20,8000,'逆向物流+IT','识别滥用退货提升拦截'),
 ('RT-C2','B级商品折价专区快速清仓通道','C验货处置','S3',0.15,3000,'渠道运营','加速B级退货商品变现减少折价损耗'),
 ('RT-C3','退货翻新重包装标准化作业流程','C验货处置','S1',0.30,2500,'仓储中心','降低可再售退货翻新成本'),
 ('RT-D1','滥用退货买家标签体系+高风险限制退货','D滥用管控','S4',0.40,3500,'风控+客服','限制穿着后退/部件缺失买家'),
 ('RT-D2','退货原因结构化强制填报（平台+自营）','D滥用管控','S4',0.10,1200,'客服+数据','提升退货原因数据质量'),
 ('RT-E1','质量问题SKU召回评估+供应商索赔通道','E质量供应链','S3',0.20,4500,'品控+采购','减少质量缺陷退货并索赔'),
 ('RT-E2','商品描述准确性审核SOP（上架前）','E质量供应链','S3',0.15,2800,'商品运营','减少描述不符退货'),
]
SRC_AMT = REASON_Q  # S1 2730 / S2 1340 / S3 1310 / S4 860
LIB_IDX = {m[0]: m for m in LIB}

# ============ 选取与测算（golden口径，脚本实算） ============
SELECT = ['RT-A1','RT-A3','RT-B1','RT-B2','RT-C1','RT-C3','RT-D1','RT-E1','RT-E2']  # 9项
EXCLUDE = ['RT-A2','RT-C2','RT-D2']
BUDGET = 45000
sel_cost = sum(LIB_IDX[s][5] for s in SELECT)
assert sel_cost <= BUDGET
# 每源最高拦截率（同源不叠加，RH-05）
src_max = {}
for s in SELECT:
    m = LIB_IDX[s]; src, rate = m[3], m[4]
    src_max[src] = max(src_max.get(src,0), rate)
SRC_MAX = src_max
exp_save_by_src = {s: round(SRC_AMT[s]*SRC_MAX[s],2) for s in SRC_MAX}
EXP_SAVE = sum(exp_save_by_src.values())
PROJ_RET = Q3_RET_TOTAL - EXP_SAVE
PROJ_RATE = PROJ_RET / Q4_COGS_PLAN
# 优先级分 = 源金额×拦截率÷成本（RH-04）
prio = {s: round(SRC_AMT[LIB_IDX[s][3]]*LIB_IDX[s][4]/LIB_IDX[s][5],4) for s in SELECT}
PRIO_SORT = sorted(prio.items(), key=lambda kv:-kv[1])
# 类别成本
CATCOST = {}
for s in SELECT:
    cat = LIB_IDX[s][2][0]  # A/B/C/D/E
    CATCOST[cat] = CATCOST.get(cat,0) + LIB_IDX[s][5]

# ============ 写附件 ============
def save(name, sheets):
    wb = Workbook(); wb.remove(wb.active)
    for title, (headers, rows, widths, ttitle, notes) in sheets:
        ws = wb.create_sheet(title)
        style_sheet(ws, headers, rows, widths, ttitle, notes=notes)
    wb.save(os.path.join(ATT, name))
    print('saved', name)

# 附件01 退货损耗原因分类汇总
rows1 = [[k, REASON_NAME[k]] + REASON_M[k] + [REASON_Q[k], f'{REASON_Q[k]/Q3_RET_TOTAL*100:.1f}%'] for k in ['S1','S2','S3','S4']]
rows1.append(['合计','—'] + [MONTH_RET[m] for m in MONTHS3] + [Q3_RET_TOTAL,'100.0%'])
save('附件01_退货损耗原因分类汇总.xlsx', [
    ('原因分类', (
        ['损耗原因','原因说明'] + MONTHS3 + ['Q3合计','占Q3退货损耗比'],
        rows1, [10,30] + [11]*3 + [11,14],
        'Q3退货损耗按原因分类明细（2025-07~09，采购成本USD）',
        [f'口径：金额=该原因退货对应商品的采购成本损耗（含折价/翻新/报废/运输）；'
         f'占比分母=Q3退货损耗合计{Q3_RET_TOTAL:,}USD；Q3退货损耗率={Q3_RET_TOTAL:,}÷COGS{Q3_COGS:,}={Q3_RET_RATE*100:.2f}%。',
         f'分类互斥且穷尽：S1买家主观/S2物流破损丢件/S3质量与描述不符/S4滥用退货，合计{Q3_RET_TOTAL:,}USD。'])),
    ('退货件数与退货率', (
        ['渠道','Q3退货件数','Q3销售件数','退货率'],
        [[c,n,s,f'{n/s*100:.2f}%'] for c,n,s in CH_RET] +
        [['合计',TOT_RET_UNITS,TOT_SALES_UNITS,f'{RET_UNIT_RATE*100:.2f}%']],
        [18,12,12,10],
        'Q3退货件数与退货率（件数口径）',
        [f'口径：退货率=当期退货件数÷当期销售件数；合计退货率={TOT_RET_UNITS:,}÷{TOT_SALES_UNITS:,}={RET_UNIT_RATE*100:.2f}%；'
         f'Q4预计销售件数{Q4_SALES_UNITS_PLAN:,}件、预计COGS{Q4_COGS_PLAN:,}USD（附件05时间要求）。'])),
    ('损失环节拆分', (
        ['环节编号','损失环节','Q3金额USD','占比'],
        [[p[0],p[1],p[2],f'{p[2]/Q3_RET_TOTAL*100:.1f}%'] for p in STAGE] +
        [['合计','—',Q3_RET_TOTAL,'100.0%']],
        [9,52,12,9],
        '退货损耗按损失环节拆分（参考口径）',
        ['口径：环节金额为退货损耗在发生链路上的分布，与原因分类（主表）交叉但不互斥替代；'
         '合计与主表一致={:,}USD，供措施定位参考。'.format(Q3_RET_TOTAL)]))])

# 附件02 退货全链路环节损耗明细
stage_rows = [
 ['P1','签收即退/拒收损耗','退回商品未拆未开封但已过退货窗口或买家拒收','退回仓无法按全新品二次销售','980','15.7%'],
 ['P2','逆向运输破损与丢件','退货运输途中挤压/淋湿/丢件','直接报废或折价','740','11.9%'],
 ['P3','验货处置降级损耗','验货判定B/C级需折价或重新贴标','折价差额+贴标人工','1,890','30.3%'],
 ['P4','翻新重包装与上架成本','可再售退货清洁/翻新/重包装后上架','翻新人工+包装物料','1,240','19.9%'],
 ['P5','滥用识别失败与报废销毁','穿着后退/部件缺失未被识别+无法再售报废','全额损失+销毁费','1,390','22.3%'],
]
stage_rows.append(['合计','—','—','—',Q3_RET_TOTAL,'100.0%'])
save('附件02_退货全链路环节损耗明细.xlsx', [
    ('环节明细', (
        ['环节','环节名称','典型情形','损耗形态','Q3金额USD','占比'],
        stage_rows, [7,22,40,26,12,9],
        '退货损耗全链路环节明细（Q3，采购成本USD）',
        [f'口径：金额=该环节归集的损耗发生额；占比分母=Q3退货损耗合计{Q3_RET_TOTAL:,}USD；'
         '环节与原因分类（附件01）为两套正交视角，合计一致。',
         '重点SKU佐证：BB-1100双人折叠车（P2运输破损高发）、NB-DB02纸尿裤（S1尺码退货）、NP-01床围（S3描述不符）、CS-200安全座椅（S4滥用高发）。'])),
    ('处置去向', (
        ['处置去向','Q3金额USD','说明'],
        [['二次上架（全新品/翻新）','3,120','P1/P3/P4中可再售部分'],
         ['B/C级折价销售','1,480','P3降级商品折价通道'],
         ['报废销毁','1,390','P5滥用+无法再售'],
         ['供应商/承运商索赔回收','250','P2破损理赔部分']],
        [24,12,50],
        'Q3退货商品处置去向（采购成本USD）',
        ['口径：处置去向金额合计=6,240USD；索赔回收250USD为已追回部分，'
         '净损耗口径=损耗总额-索赔回收=5,990USD（报告须注明是否采用净额）。']))])

# 附件03 退货防损措施库
rows3 = [[m[0],m[1],m[2],m[3],f'{m[4]*100:.0f}%',m[5],m[6],m[7]] for m in LIB]
rows3.append(['合计（12项）','—','—','—','—',sum(m[5] for m in LIB),'—','—'])
save('附件03_退货防损措施库.xlsx', [
    ('措施库', (
        ['措施编号','措施内容','类别','目标损耗源','预期拦截率','建议成本USD','责任部门','说明'],
        rows3, [9,44,10,10,11,12,14,44],
        '退货防损候选措施库（12项，Q4专项）',
        [f'口径：目标损耗源=措施承诺作用的退货损耗原因分类（附件01 S1~S4）；'
         f'预期拦截率=对该源Q3损耗金额的预期降幅；建议成本=一次性投入USD；'
         f'全部12项合计建议成本{sum(m[5] for m in LIB):,}USD，入选组合成本由方案确定。',
         '类别：A前端预防/B运输拦截/C验货处置/D滥用管控/E质量供应链。']))])

# 附件04 退货防损制定规则
rule_rows = [
 ['RH-01','选取范围','措施只能从附件03措施库12项中选取，不得自创；入选数量≥8项','自创措施视为违规'],
 ['RH-02','覆盖要求','入选措施须同时满足：①覆盖S1~S4全部4个损耗源（每源≥1项）；②A/B/C/D/E五个类别每类≥1项','双维度覆盖缺一不可'],
 ['RH-03','预算约束','入选措施建议成本合计≤$45,000（Q4退货防损专项预算）','超支方案不可批'],
 ['RH-04','优先级公式','优先级分=目标源Q3损耗金额×预期拦截率÷建议成本，保留4位小数，按分值降序','分子用附件01源合计'],
 ['RH-05','效果口径','同一损耗源多项措施不叠加，预期节省按该源最高拦截率计；同源冗余措施须在方案中标注"冗余互补"及理由','防止高估收益'],
 ['RH-06','KPI目标','2025Q4退货损耗率≤0.9%（分母=Q4预计COGS 720,000USD）；退货率≤11.5%（分母=Q4预计销售件数48,000件）；措施执行率≥85%','三项KPI缺一不可'],
 ['RH-07','责任与时限','每项措施须标注责任部门与上线时限；Q4措施须于2025-12-15前上线，跨年项标注2026Q1','—'],
 ['RH-08','排除说明','未入选措施须逐项给出排除理由（同源被高率覆盖/超预算/类别冗余等）','—'],
 ['RH-09','输出结构','方案须含：措施清单/预算分配/优先级排序/预期效果测算/覆盖与排除说明/KPI时间表六部分','—'],
 ['RH-10','数据口径','全部金额USD、采购成本口径；占比/降幅须注明分母；退货件数与金额口径分开','—'],
]
save('附件04_退货防损制定规则.xlsx', [
    ('规则', (
        ['规则编号','规则类别','规则内容','补充说明'],
        rule_rows, [9,14,86,30],
        '退货防损措施制定规则（RH-01~10）',
        ['本附件为方案制定的唯一规则依据；选取/覆盖/预算/优先级/效果/KPI/时限/排除/输出/口径均以本表为准。']))])

# 附件05 预算与资源约束
save('附件05_预算与资源约束.xlsx', [
    ('预算资源', (
        ['项目','数值','说明'],
        [['Q4退货防损专项预算','45,000 USD','一次性投入上限（RH-03）'],
         ['预算结余处理','结余留存至2026Q1','未用完不挪作他用'],
         ['人力资源','逆向物流+IT各1人专项支持','双11期间优先保障'],
         ['系统资源','验货AI分级需IT排期2周','RT-C1前置依赖'],
         ['数据资源','退货原因结构化字段已上线','RT-D2依赖现有字段']],
        [22,16,70],
        '退货防损专项预算与资源约束（Q4）',
        ['口径：预算=措施建议成本合计上限；审批权限见下表；时限要求见时间要求表。'])),
    ('审批权限', (
        ['金额区间','审批层级','说明'],
        [['单项≤$3,000','部门负责人','A/C/D/E类常规措施'],
         ['单项$3,000~$8,000','防损工作组','B/C类需工作组评审'],
         ['单项>$8,000','总经理','本库最高单项RT-C1=$8,000恰在工作组权限内'],
         ['合计>$40,000','总经理备案','方案整体须总经理备案']],
        [16,14,70],
        '措施审批权限表',
        ['口径：按单项建议成本判定审批层级；入选9项合计$38,800触发总经理备案（>$40,000? 否，38,800<40,000不触发——以实际合计判定）。'])),
    ('时间要求', (
        ['时段','要求','说明'],
        [['2025-11-15前','A/B类前端与运输措施上线','赶上双11大促'],
         ['2025-12-15前','C/D/E类验货/滥用/质量措施上线','RH-07统一时限'],
         ['2026-01~03','效果回顾与KPI验收','对照RH-06三项KPI'],
         ['2026Q1','跨年合同/系统项跟进验收','如供应商索赔条款落地']],
        [14,44,56],
        '措施上线时限要求',
        ['口径：Q4措施统一时限2025-12-15（RH-07）；双11保障要求A/B类提前至11-15。']))])

# ============ 写交付物 ============
wb = Workbook(); wb.remove(wb.active)
# Sheet1 措施清单
ws = wb.create_sheet('措施清单')
sel_rows = []
for s in SELECT:
    m = LIB_IDX[s]
    sel_rows.append([s,m[1],m[2],m[3],f'{m[4]*100:.0f}%',m[5],f'{prio[s]:.4f}',m[6],'2025-12-15前',
                     '冗余互补' if src_max[m[3]]>m[4] and m[4]<src_max[m[3]] else '—'])
style_sheet(ws, ['措施编号','措施内容','类别','目标源','预期拦截率','成本USD','优先级分','责任部门','上线时限','备注'],
            sel_rows, [9,42,10,8,11,10,10,14,12,10], '入选措施清单（9项，Q4退货防损专项）',
            notes=[f'口径：优先级分=源Q3金额×拦截率÷成本（RH-04）；成本合计{sel_cost:,}USD≤{BUDGET:,}USD（RH-03）；'
                   f'入选9项≥8项（RH-01）；覆盖S1~S4四源+A~E五类别（RH-02）；冗余互补=同源存在更高拦截率措施（RH-05）。'])
# Sheet2 预算分配
ws = wb.create_sheet('预算分配')
bud_rows = [[c, CATCOST[c], f'{CATCOST[c]/sel_cost*100:.1f}%'] for c in 'ABCDE']
bud_rows.append(['合计',sel_cost,'100.0%'])
bud_rows.append(['预算上限',BUDGET,'—'])
bud_rows.append(['结余留存',BUDGET-sel_cost,'—'])
style_sheet(ws, ['类别','成本USD','占比'], bud_rows, [16,12,10], '预算分配（按措施类别）',
            notes=[f'口径：成本=措施库建议成本合计；结余{BUDGET-sel_cost:,}USD留存至2026Q1；'
                   f'入选合计{sel_cost:,}USD<{BUDGET:,}且未超$40,000备案线，单项均≤$8,000在工作组权限内，方案报防损工作组评审。'])
# Sheet3 优先级排序
ws = wb.create_sheet('优先级排序')
prio_rows = [[i+1,s,LIB_IDX[s][1][:30],LIB_IDX[s][3],f'{LIB_IDX[s][4]*100:.0f}%',LIB_IDX[s][5],f'{p:.4f}']
             for i,(s,p) in enumerate(PRIO_SORT)]
style_sheet(ws, ['排序','措施编号','措施内容(摘要)','目标源','拦截率','成本USD','优先级分'],
            prio_rows, [6,10,34,8,9,10,11], '入选措施优先级排序（RH-04公式，降序）',
            notes=['口径：优先级分=目标源Q3损耗金额×预期拦截率÷建议成本；同源冗余措施分值反映自身参数，'
                   '边际节省按RH-05取同源最高率，二者含义不同须分开解读。'])
# Sheet4 预期效果测算
ws = wb.create_sheet('预期效果测算')
eff_rows = []
for s in ['S1','S2','S3','S4']:
    eff_rows.append([s,REASON_NAME[s],SRC_AMT[s],f'{SRC_MAX[s]*100:.0f}%',exp_save_by_src[s],
                     f'入选:{",".join(x for x in SELECT if LIB_IDX[x][3]==s)}'])
eff_rows.append(['合计','—',Q3_RET_TOTAL,'—',EXP_SAVE,'—'])
eff_rows.append(['预计Q4退货损耗','—','',f'{PROJ_RET:,.2f}','—','基线Q3损耗-预期节省'])
eff_rows.append(['预计Q4退货损耗率','—','',f'{PROJ_RATE*100:.2f}%','—',f'分母Q4预计COGS{Q4_COGS_PLAN:,}USD，目标≤0.9%'])
style_sheet(ws, ['损耗源','原因','Q3金额USD','源最高拦截率','预期节省USD','对应措施'],
            eff_rows, [8,26,11,12,13,40], '预期效果测算（RH-05同源取最高率不叠加）',
            notes=[f'口径：预期节省=Σ源Q3金额×该源入选最高拦截率；合计{EXP_SAVE:,.2f}USD/季；'
                   f'预计Q4损耗{PROJ_RET:,.2f}USD、损耗率{PROJ_RATE*100:.2f}%≤0.9%KPI（RH-06）；'
                   '同源冗余措施边际节省为0已在措施清单标注。'])
# Sheet5 覆盖与排除说明
ws = wb.create_sheet('覆盖与排除说明')
cov_rows = [['S1 买家主观','2730','RT-A1/RT-A3/RT-C3','覆盖','最高率30%(RT-C3)'],
            ['S2 物流破损丢件','1340','RT-B1/RT-B2','覆盖','最高率35%(RT-B1)'],
            ['S3 质量与描述不符','1310','RT-E1/RT-E2','覆盖','最高率20%(RT-E1)'],
            ['S4 滥用退货','860','RT-C1/RT-D1','覆盖','最高率40%(RT-D1)'],
            ['类别A前端预防','—','RT-A1/RT-A3','覆盖','≥1项'],
            ['类别B运输拦截','—','RT-B1/RT-B2','覆盖','≥1项'],
            ['类别C验货处置','—','RT-C1/RT-C3','覆盖','≥1项'],
            ['类别D滥用管控','—','RT-D1','覆盖','≥1项'],
            ['类别E质量供应链','—','RT-E1/RT-E2','覆盖','≥1项']]
style_sheet(ws, ['维度','基数USD','入选措施','判定','备注'], cov_rows, [20,10,22,8,22],
            '双维度覆盖检查（RH-02）与排除措施说明（RH-08）',
            notes=['排除措施：RT-A2(S1拦截率8%被RT-C3 30%/RT-A1 12%覆盖且成本效益最低)、'
                   'RT-C2(S3拦截率15%被RT-E1 20%覆盖)、RT-D2(S4拦截率10%被RT-D1 40%/RT-C1 20%覆盖)；'
                   '三项均为同源低率冗余，排除不影响覆盖与预算。'])
# Sheet6 KPI与时间表
ws = wb.create_sheet('KPI与时间表')
kpi_rows = [
 ['KPI1','2025Q4退货损耗率','≤0.9%','分母=Q4预计COGS 720,000USD','预计0.60%（4,346÷720,000）','达标'],
 ['KPI2','2025Q4退货率','≤11.5%','分母=Q4预计销售件数48,000件','Q3基线12.00%（5,100÷42,500）','前端措施预期改善'],
 ['KPI3','措施执行率','≥85%','分母=各措施应执行天数','Q4考核','—'],
]
style_sheet(ws, ['KPI','指标','目标','口径/分母','当前预计','状态'], kpi_rows, [7,20,10,34,34,14],
            'KPI目标与上线时间表（RH-06/07）',
            notes=['时间表：A/B类措施2025-11-15前上线（双11保障）；C/D/E类2025-12-15前上线；'
                   '2026-01~03效果回顾验收；跨年供应商索赔条款2026Q1跟进。'])
wb.save(os.path.join(DEL, '退货防损专项措施方案.xlsx'))
print('saved deliverable')

# ============ derived.json ============
derived = dict(
    reason_m=REASON_M, reason_q=REASON_Q, reason_name=REASON_NAME, months3=MONTHS3,
    month_ret=MONTH_RET, q3_ret_total=Q3_RET_TOTAL, q3_cogs=Q3_COGS, q3_ret_rate=Q3_RET_RATE,
    ch_ret=CH_RET, tot_ret_units=TOT_RET_UNITS, tot_sales_units=TOT_SALES_UNITS,
    ret_unit_rate=RET_UNIT_RATE, q4_sales_units=Q4_SALES_UNITS_PLAN, q4_cogs=Q4_COGS_PLAN,
    stage=STAGE, lib=LIB, select=SELECT, exclude=EXCLUDE, budget=BUDGET,
    sel_cost=sel_cost, src_max=SRC_MAX, exp_save_by_src=exp_save_by_src,
    exp_save=EXP_SAVE, proj_ret=PROJ_RET, proj_rate=PROJ_RATE,
    prio=prio, prio_sort=PRIO_SORT, catcost=CATCOST,
)
json.dump(derived, open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)

print('=== derived ===')
print('reason_q', REASON_Q, 'total', Q3_RET_TOTAL, 'rate', round(Q3_RET_RATE*100,2),'%')
print('ret_unit_rate', round(RET_UNIT_RATE*100,2),'%')
print('sel_cost', sel_cost, 'exp_save', EXP_SAVE, 'proj_ret', PROJ_RET, 'proj_rate', round(PROJ_RATE*100,2),'%')
print('src_max', SRC_MAX)
print('prio_sort', PRIO_SORT)
print('catcost', CATCOST)
